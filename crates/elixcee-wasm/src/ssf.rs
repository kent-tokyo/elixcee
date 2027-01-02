// SPDX-License-Identifier: Apache-2.0
//
// Rust port of ssf 0.11.2 (https://www.npmjs.com/package/ssf),
// Copyright (C) 2013-present SheetJS LLC, licensed under the Apache License 2.0.
// The fraction search follows frac 1.1.2, Copyright (C) 2012-present SheetJS.
// Changed from the original: rewritten in Rust; the ids 67-71 resolve as in
// xlsx 0.20.3; the parenthesised and phone-number branches, which `format`
// cannot reach, are left out.

//! SheetJS-compatible number format evaluation for `@elixcee/xlsx`.
//!
//! This reproduces SheetJS's text, quirks included, because the package
//! promises SheetJS's results. elixcee's own engine follows Excel instead
//! (`elixcee_vba::formula::numfmt`).

use crate::js_num::{round, to_exponential, to_fixed, to_int32, to_precision, to_string};

/// A cell value as the formatter sees it.
#[derive(Clone, Copy, Debug)]
pub enum Value<'a> {
    Number(f64),
    Text(&'a str),
    Bool(bool),
}

/// What the original throws: an `Error`, a `RangeError`, a `TypeError` or a
/// bare string.
#[derive(Debug, PartialEq)]
pub enum SsfError {
    Error(String),
    Range(String),
    Type(String),
    Thrown(String),
}

type Result<T> = std::result::Result<T, SsfError>;

pub const GENERAL: &str = "General";

/// Built-in formats by id, in id order.
pub const TABLE: [(u32, &str); 29] = [
    (0, GENERAL),
    (1, "0"),
    (2, "0.00"),
    (3, "#,##0"),
    (4, "#,##0.00"),
    (9, "0%"),
    (10, "0.00%"),
    (11, "0.00E+00"),
    (12, "# ?/?"),
    (13, "# ??/??"),
    (14, "m/d/yy"),
    (15, "d-mmm-yy"),
    (16, "d-mmm"),
    (17, "mmm-yy"),
    (18, "h:mm AM/PM"),
    (19, "h:mm:ss AM/PM"),
    (20, "h:mm"),
    (21, "h:mm:ss"),
    (22, "m/d/yy h:mm"),
    (37, "#,##0 ;(#,##0)"),
    (38, "#,##0 ;[Red](#,##0)"),
    (39, "#,##0.00;(#,##0.00)"),
    (40, "#,##0.00;[Red](#,##0.00)"),
    (45, "mm:ss"),
    (46, "[h]:mm:ss"),
    (47, "mmss.0"),
    (48, "##0.0E+0"),
    (49, "@"),
    (56, "\"上午/下午 \"hh\"時\"mm\"分\"ss\"秒 \""),
];

/// The built-in format with this id.
pub fn builtin(id: u32) -> Option<&'static str> {
    TABLE
        .binary_search_by_key(&id, |entry| entry.0)
        .ok()
        .map(|i| TABLE[i].1)
}

/// The id whose format stands in for `id` when the table has no entry.
pub fn substitute_id(id: u32) -> Option<u32> {
    Some(match id {
        5..=8 => id + 32,
        23..=26 => 0,
        27..=31 | 50..=58 => 14,
        59..=62 | 67..=68 | 72..=75 => id - 58,
        69..=71 => id - 57,
        76..=78 => id - 56,
        79..=81 => id - 34,
        _ => return None,
    })
}

/// Formats for ids that have neither an entry nor a substitute.
pub fn fallback(id: u32) -> &'static str {
    match id {
        63 => "\"$\"#,##0_);\\(\"$\"#,##0\\)",
        64 => "\"$\"#,##0_);[Red]\\(\"$\"#,##0\\)",
        65 => "\"$\"#,##0.00_);\\(\"$\"#,##0.00\\)",
        66 => "\"$\"#,##0.00_);[Red]\\(\"$\"#,##0.00\\)",
        41 => "_(* #,##0_);_(* \\(#,##0\\);_(* \"-\"_);_(@_)",
        42 => "_(\"$\"* #,##0_);_(\"$\"* \\(#,##0\\);_(\"$\"* \"-\"_);_(@_)",
        43 => "_(* #,##0.00_);_(* \\(#,##0.00\\);_(* \"-\"??_);_(@_)",
        44 => "_(\"$\"* #,##0.00_);_(\"$\"* \\(#,##0.00\\);_(\"$\"* \"-\"??_);_(@_)",
        _ => GENERAL,
    }
}

pub fn is_general(format: &str) -> bool {
    format
        .as_bytes()
        .first_chunk::<7>()
        .is_some_and(|start| start.eq_ignore_ascii_case(b"general"))
}

/// `String.prototype.substr` on characters.
fn substr(text: &[char], start: isize, len: isize) -> &[char] {
    let size = text.len() as isize;
    let start = if start < 0 {
        (size + start).max(0)
    } else {
        start.min(size)
    };
    let end = (start + len.max(0)).min(size);
    &text[start as usize..end as usize]
}

fn string(text: &[char]) -> String {
    text.iter().collect()
}

fn pad0(text: &str, width: usize) -> String {
    format!("{}{text}", "0".repeat(width.saturating_sub(text.len())))
}

fn pad_left(text: &str, width: usize) -> String {
    format!("{text:>width$}")
}

fn pad_right(text: &str, width: usize) -> String {
    format!("{text:<width$}")
}

fn pow10(exp: i32) -> f64 {
    10f64.powf(f64::from(exp))
}

/// `Math.floor(Math.log(x) * Math.LOG10E)`.
fn log10_floor(x: f64) -> f64 {
    (x.ln() * std::f64::consts::LOG10_E).floor()
}

// ---- dates ----

/// A serial number split into calendar fields. The fields are `f64` because a
/// text value reaches them as `NaN`.
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct DateCode {
    pub days: f64,
    pub seconds: f64,
    pub fraction: f64,
    pub y: i32,
    pub m: u32,
    pub d: u32,
    pub h: f64,
    pub min: f64,
    pub s: f64,
    pub weekday: u32,
}

/// Gregorian date of a day count from 1970-01-01.
fn civil_from_days(days: i64) -> (i32, u32, u32) {
    let z = days + 719_468;
    let era = z.div_euclid(146_097);
    let doe = z.rem_euclid(146_097);
    let yoe = (doe - doe / 1460 + doe / 36_524 - doe / 146_096) / 365;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let day = doy - (153 * mp + 2) / 5 + 1;
    let month = if mp < 10 { mp + 3 } else { mp - 9 };
    let year = yoe + era * 400 + i64::from(month <= 2);
    (year as i32, month as u32, day as u32)
}

pub fn parse_date_code(v: f64, date1904: bool, hijri: bool) -> Option<DateCode> {
    if !(0.0..=2_958_465.0).contains(&v) && !v.is_nan() {
        return None;
    }
    let mut date = i64::from(to_int32(v));
    let whole = date as f64;
    let mut time = (86400.0 * (v - whole)).floor();
    let mut code = DateCode {
        days: whole,
        seconds: time,
        fraction: 86400.0 * (v - whole) - time,
        y: 0,
        m: 0,
        d: 0,
        h: 0.0,
        min: 0.0,
        s: 0.0,
        weekday: 0,
    };
    if code.fraction.abs() < 1e-6 {
        code.fraction = 0.0;
    }
    if date1904 {
        date += 1462;
    }
    if code.fraction > 0.9999 {
        code.fraction = 0.0;
        time += 1.0;
        if time == 86400.0 {
            time = 0.0;
            code.seconds = 0.0;
            date += 1;
            code.days += 1.0;
        }
    }
    (code.y, code.m, code.d, code.weekday) = match date {
        60 if hijri => (1317, 10, 29, 3),
        60 => (1900, 2, 29, 3),
        0 if hijri => (1317, 8, 29, 6),
        0 => (1900, 1, 0, 6),
        _ => {
            if date > 60 {
                date -= 1;
            }
            // Day 1 is 1900-01-01, which is 25567 days before 1970-01-01.
            let epoch_day = date - 1 - 25_567;
            let (y, m, d) = civil_from_days(epoch_day);
            let mut weekday = (epoch_day + 4).rem_euclid(7) as u32;
            if if hijri { epoch_day <= 0 } else { date < 60 } {
                weekday = (weekday + 6) % 7;
            }
            (if hijri { y - 581 } else { y }, m, d, weekday)
        }
    };
    code.s = time % 60.0;
    time = (time / 60.0).floor();
    code.min = time % 60.0;
    code.h = (time / 60.0).floor();
    Some(code)
}

const DAYS: [&str; 7] = [
    "Sunday",
    "Monday",
    "Tuesday",
    "Wednesday",
    "Thursday",
    "Friday",
    "Saturday",
];
const MONTHS: [&str; 12] = [
    "January",
    "February",
    "March",
    "April",
    "May",
    "June",
    "July",
    "August",
    "September",
    "October",
    "November",
    "December",
];

fn write_date(kind: char, fmt: &str, val: &DateCode, subsecond_digits: usize) -> Result<String> {
    let len = fmt.chars().count();
    let (out, width) = match kind {
        'b' | 'y' => {
            let y = if kind == 'b' { val.y + 543 } else { val.y };
            if len <= 2 {
                (f64::from(y % 100), 2)
            } else {
                (f64::from(y % 10000), 4)
            }
        }
        'm' => {
            let name = MONTHS[val.m as usize - 1];
            match len {
                1 | 2 => (f64::from(val.m), len),
                3 => return Ok(name[..3].into()),
                5 => return Ok(name[..1].into()),
                _ => return Ok(name.into()),
            }
        }
        'd' => {
            let name = DAYS[val.weekday as usize];
            match len {
                1 | 2 => (f64::from(val.d), len),
                3 => return Ok(name[..3].into()),
                _ => return Ok(name.into()),
            }
        }
        'h' | 'H' | 'M' if len > 2 => {
            let unit = if kind == 'M' { "minute" } else { "hour" };
            return Err(SsfError::Thrown(format!("bad {unit} format: {fmt}")));
        }
        'h' => (1.0 + (val.h + 11.0) % 12.0, len),
        'H' => (val.h, len),
        'M' => (val.min, len),
        's' => {
            if !matches!(fmt, "s" | "ss" | ".0" | ".00" | ".000") {
                return Err(SsfError::Thrown(format!("bad second format: {fmt}")));
            }
            if val.fraction == 0.0 && (fmt == "s" || fmt == "ss") {
                return Ok(pad0(&to_string(val.s), len));
            }
            let scale = match subsecond_digits {
                0 => 1.0,
                1 => 10.0,
                3 => 1000.0,
                _ => 100.0,
            };
            let mut ss = round(scale * (val.s + val.fraction));
            if ss >= 60.0 * scale {
                ss = 0.0;
            }
            if fmt == "s" {
                return Ok(to_string(ss / scale));
            }
            let text: Vec<char> = pad0(&to_string(ss), 2 + subsecond_digits).chars().collect();
            return Ok(if fmt == "ss" {
                string(substr(&text, 0, 2))
            } else {
                format!(".{}", string(substr(&text, 2, len as isize - 1)))
            });
        }
        'Z' => {
            let hours = val.days * 24.0 + val.h;
            let out = match fmt {
                "[h]" | "[hh]" => hours,
                "[m]" | "[mm]" => hours * 60.0 + val.min,
                "[s]" | "[ss]" => (hours * 60.0 + val.min) * 60.0 + round(val.s + val.fraction),
                _ => return Err(SsfError::Thrown(format!("bad abstime format: {fmt}"))),
            };
            (out, if len == 3 { 1 } else { 2 })
        }
        'e' => (f64::from(val.y), 1),
        _ => return Ok(String::new()),
    };
    Ok(pad0(&to_string(out), width))
}

// ---- General ----

/// Drop a trailing `.000`, or the zeros after the last non-zero decimal.
fn strip_decimal(text: &str) -> String {
    match text.split_once('.') {
        Some((int, decimals)) if decimals.bytes().all(|b| b.is_ascii_digit()) => {
            let kept = decimals.trim_end_matches('0');
            if kept.is_empty() {
                int.to_string()
            } else {
                format!("{int}.{kept}")
            }
        }
        _ => text.to_string(),
    }
}

/// Trim the mantissa and use at least two exponent digits.
fn normalize_exp(text: String) -> String {
    let Some((mantissa, exp)) = text.split_once('E') else {
        return text;
    };
    let pad = if exp.len() == 2 { "0" } else { "" };
    format!(
        "{}E{}{pad}{}",
        strip_decimal(mantissa),
        &exp[..1],
        &exp[1..]
    )
}

fn general_number(v: f64) -> String {
    if f64::from(to_int32(v)) == v {
        return to_string(v);
    }
    let exp = log10_floor(v.abs()) as i32;
    let width = if v < 0.0 { 12 } else { 11 };
    let text = match exp {
        -4..=-1 => to_precision(v, (10 + exp) as usize),
        -9..=9 => {
            let fixed = strip_decimal(&to_fixed(v, 12));
            if fixed.len() <= width {
                fixed
            } else {
                let precise = to_precision(v, 10);
                if precise.len() <= width {
                    precise
                } else {
                    to_exponential(v, 5)
                }
            }
        }
        10 => to_fixed(v, 10).chars().take(12).collect(),
        _ => {
            let fixed = strip_decimal(&to_fixed(v, 11));
            if fixed.len() > width || fixed == "0" || fixed == "-0" {
                to_precision(v, 6)
            } else {
                fixed
            }
        }
    };
    strip_decimal(&normalize_exp(text.to_uppercase()))
}

pub fn general(v: Value) -> String {
    match v {
        Value::Text(text) => text.to_string(),
        Value::Bool(b) => if b { "TRUE" } else { "FALSE" }.into(),
        Value::Number(n) => general_number(n),
    }
}

// ---- numbers ----

fn commaify(text: &str) -> String {
    if text.len() <= 3 {
        return text.to_string();
    }
    let first = text.len() % 3;
    let mut out = text[..first].to_string();
    for i in (first..text.len()).step_by(3) {
        if !out.is_empty() {
            out.push(',');
        }
        out.push_str(&text[i..i + 3]);
    }
    out
}

/// Placeholder text for digits that are not there.
fn hashq(format: &str) -> String {
    format
        .chars()
        .filter(|c| *c != '#')
        .map(|c| if c == '?' { ' ' } else { c })
        .collect()
}

fn rounded(val: f64, places: usize) -> String {
    let scale = pow10(places as i32);
    to_string(round(val * scale) / scale)
}

/// The decimals of `val` as an integer, and whether rounding carried over.
fn decimals(val: f64, places: usize) -> (f64, bool) {
    let scaled = round((val - val.floor()) * pow10(places as i32));
    if places < to_string(scaled).len() {
        (0.0, true)
    } else {
        (scaled, false)
    }
}

fn floor_text(val: f64) -> String {
    if val < 2_147_483_647.0 && val > -2_147_483_648.0 {
        return to_string(if val >= 0.0 {
            val.trunc()
        } else {
            f64::from(to_int32(val - 1.0))
        });
    }
    to_string(val.floor())
}

/// Best fraction with a denominator up to `max`: whole part, numerator,
/// denominator.
fn fraction(x: f64, max: f64, mixed: bool) -> (f64, f64, f64) {
    let (mut p2, mut p1, mut p) = (0.0, 1.0, 0.0);
    let (mut q2, mut q1, mut q) = (1.0, 0.0, 0.0);
    let mut b = x;
    while q1 < max {
        let a = f64::floor(b);
        p = a * p1 + p2;
        q = a * q1 + q2;
        if b - a < 0.000_000_05 {
            break;
        }
        b = 1.0 / (b - a);
        (p2, p1, q2, q1) = (p1, p, q1, q);
    }
    if q > max {
        (p, q) = if q1 > max { (p2, q2) } else { (p1, q1) };
    }
    if !mixed {
        return (0.0, p, q);
    }
    let whole = (p / q).floor();
    (whole, p - whole * q, q)
}

fn precision_error(method: &str, min: i32) -> SsfError {
    SsfError::Range(format!("{method}() argument must be between {min} and 100"))
}

fn write_exponent(fmt: &str, val: f64, integer: bool) -> Result<String> {
    let find = |needle| fmt.find(needle).map_or(-1, |i| i as i32);
    let idx = find('E') - find('.') - 1;
    let hashes = fmt.trim_start_matches('#');
    let engineering = hashes.len() < fmt.len()
        && hashes.len() == 6
        && hashes.starts_with('0')
        && hashes.ends_with("0E+0");
    let mut out;
    if engineering {
        if val == 0.0 {
            return Ok("0.0E+0".into());
        }
        if val < 0.0 {
            return Ok(format!("-{}", write_exponent(fmt, -val, integer)?));
        }
        let mut period = find('.');
        if period == -1 {
            period = find('E');
        }
        let mut ee = (log10_floor(val) as i32) % period;
        if ee < 0 {
            ee += period;
        }
        let precision = idx + 1 + (period + ee) % period;
        if !(1..=100).contains(&precision) {
            return Err(precision_error("toPrecision", 1));
        }
        out = to_precision(val / pow10(ee), precision as usize);
        if !out.contains('e') {
            let full = log10_floor(val) as i32;
            if out.contains('.') {
                out.push_str(&format!("E+{}", full - ee));
            } else {
                let exp = full - out.len() as i32 + ee;
                out = format!("{}.{}E+{exp}", &out[..1], &out[1..]);
            }
            while !integer && out.starts_with("0.") {
                let chars: Vec<char> = out.chars().collect();
                let period = period as isize;
                let before = out.clone();
                out = format!(
                    "0{}.{}",
                    string(substr(&chars, 2, period)),
                    string(substr(&chars, 2 + period, isize::MAX / 2))
                );
                let significant = out.trim_start_matches('0');
                out = match significant.chars().next() {
                    Some('1'..='9') => significant.to_string(),
                    Some('.') => format!("0{significant}"),
                    _ => out,
                };
                if out == before {
                    break;
                }
            }
            out = out.replacen("+-", "-", 1);
        }
        out = shift_point(&out, ((period + ee) % period) as usize, ee as usize);
    } else {
        if !(0..=100).contains(&idx) {
            return Err(precision_error("toExponential", 0));
        }
        out = to_exponential(val, idx as usize);
    }
    let bytes = out.as_bytes();
    if fmt.ends_with("E+00")
        && bytes.len() >= 3
        && bytes[bytes.len() - 3] == b'e'
        && bytes[bytes.len() - 1].is_ascii_digit()
        && matches!(bytes[bytes.len() - 2], b'+' | b'-')
    {
        out.insert(out.len() - 1, '0');
    }
    if fmt.contains("E-") {
        out = out.replacen("e+", "e", 1);
    }
    Ok(out.replacen('e', "E", 1))
}

/// Move the decimal point of `1.234E+5` right; `skip` is where the decimals
/// that stay behind it start.
fn shift_point(text: &str, by: usize, skip: usize) -> String {
    let unsigned = text.trim_start_matches(['+', '-']);
    let sign = &text[..text.len() - unsigned.len()];
    let Some((mantissa, exp)) = unsigned.split_once(['E', 'e']) else {
        return text.to_string();
    };
    let Some((int, dec)) = mantissa.split_once('.') else {
        return text.to_string();
    };
    if sign.len() > 1 || !(int.bytes().chain(dec.bytes())).all(|b| b.is_ascii_digit()) {
        return text.to_string();
    }
    format!(
        "{sign}{int}{}.{}E{exp}",
        &dec[..by.min(dec.len())],
        &dec[skip.min(dec.len())..]
    )
}

/// The `?…/…` tail of a fraction format.
struct Fraction<'a> {
    numerator: &'a str,
    before: &'a str,
    after: &'a str,
    denominator: &'a str,
}

fn take_while(text: &str, accept: impl Fn(char) -> bool) -> (&str, &str) {
    let end = text.find(|c| !accept(c)).unwrap_or(text.len());
    text.split_at(end)
}

fn parse_fraction<'a>(
    text: &'a str,
    numerator: impl Fn(char) -> bool,
    denominator: impl Fn(char) -> bool,
) -> Option<Fraction<'a>> {
    let (numerator, rest) = take_while(text, numerator);
    let (before, rest) = rest.split_at(usize::from(rest.starts_with(' ')));
    let rest = rest.strip_prefix('/')?;
    let (after, rest) = rest.split_at(usize::from(rest.starts_with(' ')));
    let (denominator, _) = take_while(rest, denominator);
    (!numerator.is_empty() && !denominator.is_empty()).then_some(Fraction {
        numerator,
        before,
        after,
        denominator,
    })
}

fn is_placeholder(c: char) -> bool {
    matches!(c, '#' | '0' | '?')
}

fn is_digit_slot(c: char) -> bool {
    matches!(c, '#' | '0')
}

/// The decimals of a `prefix.00`-style format whose last character is `0`.
fn fixed_places(fmt: &str, prefix: &str) -> Option<usize> {
    let places = fmt.strip_prefix(prefix)?;
    (places.ends_with('0') && places.chars().all(is_digit_slot)).then_some(places.len())
}

/// Write `val` through one run of digit placeholders. `integer` is the
/// original's separate path for 32-bit integers; `text` marks a value that is
/// a string in JavaScript, which has no `toFixed`.
fn write_number(fmt: &str, val: f64, integer: bool, text: bool) -> Result<String> {
    if fmt.ends_with(',') {
        let mut idx = fmt.len() - 1;
        while idx > 0 && fmt.as_bytes()[idx - 1] == b',' {
            idx -= 1;
        }
        let scale = pow10(3 * (fmt.len() - idx) as i32);
        return write_num(&fmt[..idx], val / scale, false);
    }
    let percents = fmt.matches('%').count();
    if percents > 0 {
        let scaled = val * pow10(2 * percents as i32);
        let out = write_num(&fmt.replace('%', ""), scaled, false)?;
        return Ok(out + &"%".repeat(percents));
    }
    let no_method = |name: &str| SsfError::Type(format!("val.{name} is not a function"));
    if fmt.contains('E') {
        if text {
            return Err(no_method("toExponential"));
        }
        return write_exponent(fmt, val, integer);
    }
    let magnitude = val.abs();
    let sign = if val < 0.0 { "-" } else { "" };
    let all = |accept: fn(char) -> bool| !fmt.is_empty() && fmt.chars().all(accept);

    if fmt.len() > 1 && all(|c| c == '0') {
        return Ok(format!(
            "{sign}{}",
            pad0(&to_string(round(magnitude)), fmt.len())
        ));
    }
    if all(|c| matches!(c, '#' | '?')) {
        let out = to_string(round(val));
        let out = if out == "0" { String::new() } else { out };
        return Ok(if out.len() > fmt.len() {
            out
        } else {
            hashq(&fmt[..fmt.len() - out.len()]) + &out
        });
    }
    if let Some(f) = fmt
        .match_indices("# ?")
        .find_map(|(at, _)| parse_fraction(&fmt[at + 2..], |c| c == '?', |c| c.is_ascii_digit()))
    {
        let den: f64 = f.denominator.parse().unwrap_or(f64::INFINITY);
        let total = round(magnitude * den);
        let whole = (total / den).floor();
        let numerator = total - whole * den;
        let whole = if whole == 0.0 {
            String::new()
        } else {
            to_string(whole)
        };
        let tail = if numerator == 0.0 {
            " ".repeat(f.numerator.len() + 1 + f.denominator.len())
        } else {
            format!(
                "{}{}/{}{}",
                pad_left(&to_string(numerator), f.numerator.len()),
                f.before,
                f.after,
                pad0(&to_string(den), f.denominator.len())
            )
        };
        return Ok(format!("{sign}{whole} {tail}"));
    }
    let unhashed = fmt.trim_start_matches('#');
    let hashes = fmt.len() - unhashed.len();
    if hashes > 0 && !unhashed.is_empty() && unhashed.chars().all(|c| c == '0') {
        return Ok(format!(
            "{sign}{}",
            pad0(&to_string(round(magnitude)), unhashed.len())
        ));
    }
    if let Some(rest) = unhashed.trim_start_matches('0').strip_prefix('.') {
        let (places, _) = take_while(rest, is_digit_slot);
        if !places.is_empty() {
            let out = if integer {
                to_string(val)
            } else {
                rounded(val, places.len())
            };
            let zeros = hashq(places);
            let mut out = match out.split_once('.') {
                None => format!("{out}.{zeros}"),
                Some((_, dec)) if dec.bytes().all(|b| b.is_ascii_digit()) => {
                    let missing = zeros.len().saturating_sub(dec.len());
                    out + &"0".repeat(missing)
                }
                Some(_) => out,
            };
            if !fmt.contains("0.") && out.starts_with("0.") {
                out.remove(0);
            }
            return Ok(out);
        }
    }
    let fmt = if hashes > 0 && unhashed.starts_with(['0', '.']) {
        unhashed
    } else {
        fmt
    };
    if let Some((zeros, hashes)) = fmt.split_once('.')
        && zeros.chars().all(|c| c == '0')
        && hashes.chars().all(|c| c == '#')
    {
        let mut out = if integer {
            to_string(magnitude)
        } else {
            rounded(magnitude, hashes.len())
        };
        if out.bytes().all(|b| b.is_ascii_digit()) {
            out.push('.');
        }
        if zeros.is_empty() && out.starts_with("0.") {
            out.remove(0);
        }
        return Ok(format!("{sign}{out}"));
    }
    if matches!(
        fmt.strip_suffix('.').unwrap_or(fmt),
        "#,##0" | "##,##0" | "###,##0"
    ) {
        return Ok(format!("{sign}{}", commaify(&to_string(round(magnitude)))));
    }
    if let Some(places) = fixed_places(fmt, "#,##0.") {
        if val < 0.0 {
            return Ok(format!("-{}", write_number(fmt, -val, integer, false)?));
        }
        let (dec, carry) = decimals(val, places);
        let whole = val.floor() + if carry { 1.0 } else { 0.0 };
        return Ok(format!(
            "{}.{}",
            commaify(&to_string(whole)),
            pad0(&to_string(dec), places)
        ));
    }
    if let Some(rest) = fmt
        .strip_prefix("#,")
        .map(|rest| rest.trim_start_matches('#'))
        .and_then(|rest| rest.strip_prefix(','))
        && rest.starts_with("#0")
    {
        return write_number(rest, val, integer, text);
    }
    if fmt.contains('-') {
        // Digits in groups, such as `000-00-0000`. `\-` arrives as `-`.
        let groups = fmt.split('-');
        if groups
            .clone()
            .all(|g| !g.is_empty() && g.chars().all(is_digit_slot))
        {
            let digits = write_number(&fmt.replace('-', ""), val, integer, text)?;
            let mut digits = digits.chars().rev();
            let out: Vec<char> = fmt
                .chars()
                .rev()
                .filter_map(|c| match c {
                    '0' => Some(digits.next().unwrap_or('0')),
                    '#' => digits.next(),
                    _ => Some(c),
                })
                .collect();
            return Ok(out.iter().rev().collect());
        }
    }
    if let Some(f) = parse_fraction(fmt, is_placeholder, is_placeholder) {
        let width = f.denominator.len().min(7);
        let (_, num, den) = fraction(magnitude, pow10(width as i32) - 1.0, false);
        let mut num = write_num(f.numerator, num, false)?;
        if num.ends_with(' ') {
            num.pop();
            num.push('0');
        }
        let den = pad_right(&to_string(den), width);
        let filler = match f.denominator.len().checked_sub(den.len()) {
            Some(missing) if missing > 0 => hashq(&f.denominator[missing..]),
            _ => String::new(),
        };
        return Ok(format!("{sign}{num}{}/{}{filler}{den}", f.before, f.after));
    }
    if let Some(f) = fmt
        .strip_prefix("# ")
        .and_then(|rest| parse_fraction(rest, is_placeholder, is_placeholder))
    {
        let width = f.numerator.len().max(f.denominator.len()).min(7);
        let (whole, num, den) = fraction(magnitude, pow10(width as i32) - 1.0, true);
        let whole = if whole != 0.0 {
            to_string(whole)
        } else if num != 0.0 {
            String::new()
        } else {
            "0".into()
        };
        let tail = if num != 0.0 {
            format!(
                "{}{}/{}{}",
                pad_left(&to_string(num), width),
                f.before,
                f.after,
                pad_right(&to_string(den), width)
            )
        } else {
            " ".repeat(2 * width + 1 + f.before.len() + f.after.len())
        };
        return Ok(format!("{sign}{whole} {tail}"));
    }
    if !fmt.is_empty() && fmt.chars().all(is_placeholder) {
        let out = to_string(round(val));
        return Ok(if fmt.len() <= out.len() {
            out
        } else {
            hashq(&fmt[..fmt.len() - out.len()]) + &out
        });
    }
    let int_slot: fn(char) -> bool = if integer {
        is_digit_slot
    } else {
        is_placeholder
    };
    if let Some((int, dec)) = fmt.split_once('.')
        && !int.is_empty()
        && !dec.is_empty()
        && int.chars().all(int_slot)
        && dec.chars().all(is_digit_slot)
    {
        if text {
            return Err(no_method("toFixed"));
        }
        let mut out = to_fixed(val, dec.len().min(10));
        let kept = out.trim_end_matches('0').len();
        if kept > 0 {
            out.truncate(kept);
        }
        let point = out.find('.').map_or(-1, |i| i as isize);
        let left = int.len() as isize - point;
        let right = fmt.len() as isize - out.len() as isize - left;
        let chars: Vec<char> = fmt.chars().collect();
        return Ok(hashq(&format!(
            "{}{out}{}",
            string(substr(&chars, 0, left)),
            string(substr(&chars, chars.len() as isize - right, isize::MAX / 2))
        )));
    }
    if let Some(places) = fixed_places(fmt, "00,000.") {
        if val < 0.0 {
            return Ok(format!("-{}", write_number(fmt, -val, integer, false)?));
        }
        let (dec, _) = decimals(val, places);
        let mut whole = commaify(&floor_text(val));
        if whole.len() == 5 && whole.as_bytes()[1] == b',' {
            whole.insert(0, '0');
        } else if whole.bytes().all(|b| b.is_ascii_digit()) {
            whole = format!("00,{}", pad0(&whole, 3));
        }
        return Ok(format!("{whole}.{}", pad0(&to_string(dec), places)));
    }
    match fmt {
        "###,###" | "##,###" | "#,###" => {
            let out = commaify(&to_string(round(magnitude)));
            return Ok(if out == "0" {
                String::new()
            } else {
                format!("{sign}{out}")
            });
        }
        "###,##0.00" if !integer => return write_number("#,##0.00", val, false, text),
        "###,###.00" | "#,###.00" if !integer => {
            let out = write_number("#,##0.00", val, false, text)?;
            return Ok(match out.strip_prefix("0.") {
                Some(rest) => format!(".{rest}"),
                None => out,
            });
        }
        _ => {}
    }
    if integer
        && let Some((int, dec)) = fmt.rsplit_once('.')
        && dec.chars().all(is_placeholder)
    {
        return Ok(format!(
            "{}.{}",
            write_number(int, val, true, false)?,
            hashq(dec)
        ));
    }
    Err(SsfError::Error(format!("unsupported format |{fmt}|")))
}

fn write_num(fmt: &str, val: f64, text: bool) -> Result<String> {
    let integer = !text && f64::from(to_int32(val)) == val;
    // `-0` is the integer 0 here, as in `(val|0) === val`.
    write_number(fmt, if val == 0.0 { 0.0 } else { val }, integer, text)
}

// ---- format codes ----

fn split_sections(fmt: &str) -> Result<Vec<&str>> {
    let mut out = Vec::new();
    let mut in_string = false;
    let mut start = 0;
    let mut chars = fmt.char_indices();
    while let Some((i, c)) = chars.next() {
        match c {
            '"' => in_string = !in_string,
            '_' | '*' | '\\' => {
                chars.next();
            }
            ';' => {
                out.push(&fmt[start..i]);
                start = i + 1;
            }
            _ => {}
        }
    }
    out.push(&fmt[start..]);
    if in_string {
        return Err(SsfError::Error(format!(
            "Format |{fmt}| unterminated string "
        )));
    }
    Ok(out)
}

/// `[h]`, `[mm]`, `[ss]` and the Thai equivalents, given a `[…]` block.
fn is_elapsed_time(block: &[char]) -> bool {
    let Some(inner) = block.strip_suffix(&[']']) else {
        return false;
    };
    inner.iter().rposition(|c| *c == '[').is_some_and(|open| {
        inner[open + 1..].iter().all(|c| {
            matches!(
                c,
                'H' | 'h' | 'M' | 'm' | 'S' | 's' | '\u{0E0A}' | '\u{0E19}' | '\u{0E17}'
            )
        })
    })
}

/// Read a `[…]` block at `i`, leaving `i` after it.
fn bracket_block(fmt: &[char], i: &mut usize) -> Vec<char> {
    let mut block = vec!['['];
    while *i < fmt.len() {
        let current = fmt[*i];
        *i += 1;
        if current == ']' || *i >= fmt.len() {
            break;
        }
        block.push(fmt[*i]);
    }
    block
}

fn starts_with_ignore_case(fmt: &[char], i: usize, word: &str) -> bool {
    let mut at = i;
    word.chars().all(|w| {
        let matched = fmt.get(at).is_some_and(|c| c.to_ascii_uppercase() == w);
        at += 1;
        matched
    })
}

/// The length of an AM/PM marker at `i`, with its texts.
fn meridiem(fmt: &[char], i: usize) -> Option<(usize, &'static str, &'static str)> {
    [
        ("A/P", 3, "A", "P"),
        ("AM/PM", 5, "AM", "PM"),
        ("上午/下午", 5, "上午", "下午"),
    ]
    .into_iter()
    .find(|(word, ..)| starts_with_ignore_case(fmt, i, word))
    .map(|(_, len, am, pm)| (len, am, pm))
}

fn general_at(fmt: &[char], i: usize) -> bool {
    starts_with_ignore_case(fmt, i, "GENERAL")
}

pub fn is_date(fmt: &str) -> bool {
    let fmt: Vec<char> = fmt.chars().collect();
    let at = |i: usize| fmt.get(i).copied().unwrap_or('\0');
    let mut i = 0;
    while i < fmt.len() {
        match fmt[i] {
            'G' => i += if general_at(&fmt, i) { 7 } else { 1 },
            '"' => {
                i += 1;
                while i < fmt.len() && fmt[i] != '"' {
                    i += 1;
                }
                i += 1;
            }
            '\\' | '_' => i += 2,
            'B' | 'b' if matches!(at(i + 1), '1' | '2') => return true,
            'B' | 'b' | 'M' | 'D' | 'Y' | 'H' | 'S' | 'E' | 'm' | 'd' | 'y' | 'h' | 's' | 'e'
            | 'g' => return true,
            'A' | 'a' | '上' => {
                if meridiem(&fmt, i).is_some() {
                    return true;
                }
                i += 1;
            }
            '[' => {
                if is_elapsed_time(&bracket_block(&fmt, &mut i)) {
                    return true;
                }
            }
            '.' | '0' | '#' => loop {
                i += 1;
                let dash = at(i) == '\\' && at(i + 1) == '-' && is_digit_slot(at(i + 2));
                if i >= fmt.len() || !("0#?.,E+-%".contains(fmt[i]) || dash) {
                    break;
                }
            },
            '?' => {
                while at(i) == '?' {
                    i += 1;
                }
            }
            '*' => {
                i += 1;
                if matches!(at(i), ' ' | '*') {
                    i += 1;
                }
            }
            '1'..='9' => {
                while at(i).is_ascii_digit() {
                    i += 1;
                }
            }
            _ => i += 1,
        }
    }
    false
}

struct Token {
    kind: char,
    text: String,
    /// The text came from an `@` that holds a number, which has no string
    /// methods in JavaScript.
    number: bool,
}

impl Token {
    fn new(kind: char, text: impl Into<String>) -> Self {
        Token {
            kind,
            text: text.into(),
            number: false,
        }
    }

    fn is_digits(&self) -> bool {
        matches!(self.kind, 'n' | '?')
    }
}

/// `Number(text)` for the numbers a cell text can hold.
fn text_to_number(text: &str) -> f64 {
    let text = text.trim();
    if text.is_empty() {
        0.0
    } else if text.contains(['n', 'N']) {
        f64::NAN
    } else {
        text.parse().unwrap_or(f64::NAN)
    }
}

/// Evaluate one section. `sections` is the original's `flen`.
fn eval(fmt_text: &str, value: Value, date1904: bool, sections: usize) -> Result<String> {
    let fmt: Vec<char> = fmt_text.chars().collect();
    let at = |i: usize| fmt.get(i).copied().unwrap_or('\0');
    let (v, text) = match value {
        Value::Number(n) => (n, None),
        Value::Text(text) => (text_to_number(text), Some(text)),
        Value::Bool(b) => (f64::NAN, Some(if b { "TRUE" } else { "FALSE" })),
    };
    let unrecognized =
        |c: char| SsfError::Error(format!("unrecognized character {c} in {fmt_text}"));
    let mut out: Vec<Token> = Vec::new();
    let mut date: Option<DateCode> = None;
    let mut last = 't';
    let mut hour = 'H';
    let mut i = 0;
    while i < fmt.len() {
        let c = fmt[i];
        match c {
            'G' => {
                if !general_at(&fmt, i) {
                    return Err(unrecognized(c));
                }
                out.push(Token::new('G', GENERAL));
                i += 7;
            }
            '"' => {
                let start = i + 1;
                i = start;
                while i < fmt.len() && fmt[i] != '"' {
                    i += 1;
                }
                out.push(Token::new('t', string(&fmt[start..i])));
                i += 1;
            }
            '\\' => {
                let escaped = fmt.get(i + 1).copied();
                let kind = escaped.filter(|c| matches!(c, '(' | ')')).unwrap_or('t');
                out.push(Token::new(
                    kind,
                    escaped.map(String::from).unwrap_or_default(),
                ));
                i += 2;
            }
            '_' => {
                out.push(Token::new('t', " "));
                i += 2;
            }
            '@' => {
                let mut token = Token::new('T', text.map_or_else(|| to_string(v), String::from));
                token.number = text.is_none();
                out.push(token);
                i += 1;
            }
            'B' | 'b' if matches!(at(i + 1), '1' | '2') => {
                if date.is_none() {
                    date = parse_date_code(v, date1904, at(i + 1) == '2');
                    if date.is_none() {
                        return Ok(String::new());
                    }
                }
                out.push(Token::new('X', string(&fmt[i..i + 2])));
                last = c;
                i += 2;
            }
            'B' | 'b' | 'M' | 'D' | 'Y' | 'H' | 'S' | 'E' | 'm' | 'd' | 'y' | 'h' | 's' | 'e'
            | 'g' => {
                if v < 0.0 {
                    return Ok(String::new());
                }
                date = date.or_else(|| parse_date_code(v, date1904, false));
                if date.is_none() {
                    return Ok(String::new());
                }
                let letter = c.to_ascii_lowercase();
                let mut run = String::new();
                while i < fmt.len() && fmt[i].to_ascii_lowercase() == letter {
                    run.push(letter);
                    i += 1;
                }
                let kind = match letter {
                    'm' if last.eq_ignore_ascii_case(&'h') => 'M',
                    'h' => hour,
                    other => other,
                };
                out.push(Token::new(kind, run));
                last = kind;
            }
            'A' | 'a' | '上' => {
                date = date.or_else(|| parse_date_code(v, date1904, false));
                match meridiem(&fmt, i) {
                    Some((len, am, pm)) => {
                        let Some(date) = &date else {
                            return Ok(String::new());
                        };
                        out.push(Token::new('T', if date.h >= 12.0 { pm } else { am }));
                        hour = 'h';
                        i += len;
                    }
                    None => {
                        out.push(Token::new('t', c));
                        i += 1;
                    }
                }
                last = c;
            }
            '[' => {
                let block = bracket_block(&fmt, &mut i);
                if block.last() != Some(&']') {
                    return Err(SsfError::Thrown(format!(
                        "unterminated \"[\" block: |{}|",
                        string(&block)
                    )));
                }
                if is_elapsed_time(&block) {
                    date = date.or_else(|| parse_date_code(v, date1904, false));
                    if date.is_none() {
                        return Ok(String::new());
                    }
                    out.push(Token::new('Z', string(&block).to_lowercase()));
                    last = block[1];
                } else if let Some(dollar) = block.iter().position(|c| *c == '$') {
                    let symbol: String = block[dollar + 1..]
                        .iter()
                        .take_while(|c| !matches!(c, '-' | '[' | ']'))
                        .collect();
                    if !is_date(fmt_text) {
                        out.push(Token::new(
                            't',
                            if symbol.is_empty() {
                                "$".into()
                            } else {
                                symbol
                            },
                        ));
                    }
                }
            }
            '.' if date.is_some() => {
                let start = i;
                i += 1;
                while at(i) == '0' {
                    i += 1;
                }
                out.push(Token::new('s', string(&fmt[start..i])));
            }
            '.' | '0' | '#' => {
                let start = i;
                i += 1;
                while i < fmt.len() && "0#?.,E+-%".contains(fmt[i]) {
                    i += 1;
                }
                out.push(Token::new('n', string(&fmt[start..i])));
            }
            '?' => {
                let start = i;
                while at(i) == '?' {
                    i += 1;
                }
                out.push(Token::new('?', string(&fmt[start..i])));
                last = c;
            }
            '*' => {
                i += 1;
                if matches!(at(i), ' ' | '*') {
                    i += 1;
                }
            }
            '(' | ')' => {
                out.push(Token::new(if sections == 1 { 't' } else { c }, c));
                i += 1;
            }
            '1'..='9' => {
                let start = i;
                while at(i).is_ascii_digit() {
                    i += 1;
                }
                out.push(Token::new('D', string(&fmt[start..i])));
            }
            ' ' => {
                out.push(Token::new(' ', " "));
                i += 1;
            }
            _ => {
                if !",$-+/():!^&'~{}<>=€acfijklopqrtuvwxzP".contains(c) {
                    return Err(unrecognized(c));
                }
                out.push(Token::new('t', c));
                i += 1;
            }
        }
    }

    // Tell minutes from months, and find the smallest time unit shown.
    let mut unit = 0;
    let mut subsecond_digits = 0;
    last = 't';
    for token in out.iter_mut().rev() {
        match token.kind {
            'h' | 'H' => {
                token.kind = hour;
                last = 'h';
                unit = unit.max(1);
            }
            's' => {
                if token.text.starts_with('.') {
                    subsecond_digits = subsecond_digits.max(token.text.len() - 1);
                }
                unit = unit.max(3);
                last = 's';
            }
            'd' | 'y' | 'M' | 'e' => last = token.kind,
            'm' if last == 's' => {
                token.kind = 'M';
                unit = unit.max(2);
            }
            'Z' => {
                for (letter, rank) in [('h', 1), ('m', 2), ('s', 3)] {
                    if token.text.contains(letter) {
                        unit = unit.max(rank);
                    }
                }
            }
            _ => {}
        }
    }
    if let Some(date) = &mut date
        && matches!(unit, 1 | 2)
    {
        if date.fraction >= 0.5 {
            date.fraction = 0.0;
            date.s += 1.0;
        }
        if date.s >= 60.0 {
            date.s = 0.0;
            date.min += 1.0;
        }
        if unit == 1 && date.min >= 60.0 {
            date.min = 0.0;
            date.h += 1.0;
        }
    }

    // Write the dates and collect the digit placeholders.
    let mut number_format = String::new();
    let mut i = 0;
    while i < out.len() {
        match out[i].kind {
            'X' => out[i] = Token::new(';', ""),
            kind @ ('d' | 'm' | 'y' | 'h' | 'H' | 'M' | 's' | 'e' | 'b' | 'Z') => {
                let date = date.as_ref().expect("a date token sets the date");
                let text = write_date(kind, &out[i].text, date, subsecond_digits)?;
                out[i] = Token::new('t', text);
            }
            'n' | '?' => {
                let mut next = i + 1;
                while next < out.len() {
                    let token = &out[next];
                    let after = out.get(next + 1);
                    let before_slots = after.is_some_and(|t| t.kind == '?');
                    let before_slash = after.is_some_and(|t| t.kind == 't' && t.text == "/");
                    let joins = match token.kind {
                        '?' | 'D' => true,
                        ' ' => before_slots || before_slash,
                        't' => before_slots || before_slash || token.text == "/",
                        _ => false,
                    };
                    if !joins {
                        break;
                    }
                    let text = std::mem::replace(&mut out[next], Token::new(';', "")).text;
                    out[i].text.push_str(&text);
                    next += 1;
                }
                number_format.push_str(&out[i].text);
                i = next - 1;
            }
            'G' => out[i] = Token::new('t', general(value)),
            _ => {}
        }
        i += 1;
    }

    if !number_format.is_empty() {
        let negate = v < 0.0 && sections > 1;
        let shown = if negate { -v } else { v };
        let mut number: Vec<char> = write_num(&number_format, shown, text.is_some() && !negate)?
            .chars()
            .collect();
        if shown < 0.0 && out[0].kind == 't' {
            number.drain(..number.len().min(1));
            out[0].text.insert(0, '-');
        }
        place_number(&mut out, &number)?;
    }
    for i in 0..out.len() {
        if out[i].is_digits() {
            let negate = sections > 1 && v < 0.0 && i > 0 && out[i - 1].text == "-";
            let shown = if negate { -v } else { v };
            out[i].text = write_num(&out[i].text, shown, text.is_some() && !negate)?;
            out[i].kind = 't';
        }
    }
    Ok(out.into_iter().map(|token| token.text).collect())
}

/// Spread the digits of `number` over the placeholder tokens, outwards from
/// the decimal point.
fn place_number(out: &mut [Token], number: &[char]) -> Result<()> {
    let mut point = None;
    for (i, token) in out.iter().enumerate() {
        if token.kind != 't' {
            if token.number {
                return Err(SsfError::Type("out[i].v.indexOf is not a function".into()));
            }
            if token.text.contains('.') {
                point = Some(i);
                break;
            }
        }
    }
    if number.contains(&'E') {
        return Ok(());
    }
    let mut last = None;
    let Some(point) = point else {
        let mut at = number.len() as isize - 1;
        for i in (0..out.len()).rev() {
            if !out[i].is_digits() {
                continue;
            }
            let len = out[i].text.chars().count() as isize;
            out[i].text = if at >= len - 1 {
                at -= len;
                string(substr(number, at + 1, len))
            } else if at < 0 {
                String::new()
            } else {
                let rest = string(substr(number, 0, at + 1));
                at = -1;
                rest
            };
            out[i].kind = 't';
            last = Some(i);
        }
        if let Some(last) = last.filter(|_| at >= 0) {
            let rest = string(substr(number, 0, at + 1));
            out[last].text.insert_str(0, &rest);
        }
        return Ok(());
    };

    let number_point = number
        .iter()
        .position(|c| *c == '.')
        .map_or(-1, |i| i as isize);
    let mut at = number_point - 1;
    for i in (0..=point).rev() {
        if !out[i].is_digits() {
            continue;
        }
        let slots: Vec<char> = out[i].text.chars().collect();
        let split = if i == point {
            slots.iter().position(|c| *c == '.').unwrap_or(slots.len())
        } else {
            slots.len()
        };
        let mut text: Vec<char> = slots[split..].iter().rev().copied().collect();
        for slot in slots[..split].iter().rev() {
            if at >= 0 && is_digit_slot(*slot) {
                text.push(number[at as usize]);
                at -= 1;
            }
        }
        out[i].text = text.iter().rev().collect();
        out[i].kind = 't';
        last = Some(i);
    }
    if let Some(last) = last.filter(|_| at >= 0) {
        let rest = string(substr(number, 0, at + 1));
        out[last].text.insert_str(0, &rest);
    }
    let mut at = (number_point + 1) as usize;
    for (i, token) in out.iter_mut().enumerate().skip(point) {
        if !(token.is_digits() || token.kind == '(' || i == point) {
            continue;
        }
        let slots: Vec<char> = token.text.chars().collect();
        let split = if i == point {
            slots.iter().position(|c| *c == '.').map_or(0, |p| p + 1)
        } else {
            0
        };
        let mut text = string(&slots[..split]);
        for _ in split..slots.len() {
            if let Some(digit) = number.get(at) {
                text.push(*digit);
                at += 1;
            }
        }
        token.text = text;
        token.kind = 't';
    }
    Ok(())
}

/// A `[>=100]`-style condition anywhere in the section.
fn condition(section: &str) -> Option<(&str, f64)> {
    section.match_indices('[').find_map(|(open, _)| {
        let rest = &section[open + 1..];
        let operator = ["=", ">=", ">", "<>", "<=", "<"]
            .into_iter()
            .find(|op| rest.starts_with(op))?;
        let number = &rest[operator.len()..rest.find(']')?];
        let digits = number.strip_prefix('-').unwrap_or(number);
        let (int, dec) = digits.split_once('.').unwrap_or((digits, ""));
        let valid = !int.is_empty() && int.bytes().chain(dec.bytes()).all(|b| b.is_ascii_digit());
        valid.then(|| (operator, number.parse().unwrap_or(f64::NAN)))
    })
}

fn holds(v: f64, condition: Option<(&str, f64)>) -> bool {
    condition.is_some_and(|(operator, threshold)| match operator {
        "=" => v == threshold,
        ">" => v > threshold,
        "<" => v < threshold,
        "<>" => v != threshold,
        ">=" => v >= threshold,
        _ => v <= threshold,
    })
}

fn has_condition(section: &str) -> bool {
    ["[=", "[<", "[>"]
        .iter()
        .any(|start| section.contains(start))
}

/// The section that applies to `v`, with the section count `eval` needs.
fn choose_section<'a>(fmt: &'a str, v: Value) -> Result<(usize, &'a str)> {
    let sections = split_sections(fmt)?;
    let count = sections.len();
    let last = sections[count - 1];
    let has_text = last.contains('@');
    let shown = if count < 4 && has_text {
        count - 1
    } else {
        count
    };
    if count > 4 {
        return Err(SsfError::Error(format!(
            "cannot find right format for |{}|",
            sections.join("|")
        )));
    }
    let Value::Number(v) = v else {
        return Ok((4, if count == 4 || has_text { last } else { "@" }));
    };
    let [positive, negative, zero] = match (count, has_text) {
        (1, true) => [GENERAL; 3],
        (1, false) => [sections[0]; 3],
        (2, true) => [sections[0]; 3],
        (2, false) | (3, true) => [sections[0], sections[1], sections[0]],
        _ => [sections[0], sections[1], sections[2]],
    };
    if has_condition(positive) || has_condition(negative) {
        let (first, second) = (condition(positive), condition(negative));
        let chosen = if holds(v, first) {
            positive
        } else if holds(v, second) || first.is_none() || second.is_none() {
            negative
        } else {
            zero
        };
        return Ok((shown, chosen));
    }
    let chosen = if v > 0.0 {
        positive
    } else if v < 0.0 {
        negative
    } else {
        zero
    };
    Ok((shown, chosen))
}

/// Format `v` with a format code.
pub fn format(fmt: &str, v: Value, date1904: bool) -> Result<String> {
    if is_general(fmt) {
        return Ok(general(v));
    }
    let (sections, section) = choose_section(fmt, v)?;
    if is_general(section) {
        return Ok(general(v));
    }
    if matches!(v, Value::Text("")) {
        return Ok(String::new());
    }
    eval(section, v, date1904, sections)
}
