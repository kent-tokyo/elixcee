//! Engineering functions.

use super::*;

// ── Engineering ─────────────────────────────────────────────────────────────

pub(super) const MAX_BITWISE_VALUE: u64 = (1u64 << 48) - 1;

pub(super) fn bitwise_integer(value: &Variant, name: &str) -> Result<u64, Variant> {
    let number = match to_float(value) {
        Ok(number) => number,
        Err(_) => return Err(Variant::Error(ExcelError::Value)),
    };
    if !number.is_finite() || number < 0.0 || number > MAX_BITWISE_VALUE as f64 {
        return Err(Variant::Error(ExcelError::Num));
    }
    let integer = number.trunc();
    if integer > i64::MAX as f64 {
        return Err(Variant::Error(ExcelError::Num));
    }
    let result = integer as u64;
    if result > MAX_BITWISE_VALUE {
        return Err(Variant::Error(ExcelError::Num));
    }
    let _ = name;
    Ok(result)
}

pub(super) fn func_bitwise(
    args: &[FormulaExpr],
    cells: &CellMap,
    name: &str,
) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err(format!("{name} requires 2 arguments"));
    }
    let left = match bitwise_integer(&evaluate(&args[0], cells)?, name) {
        Ok(value) => value,
        Err(error) => return Ok(error),
    };
    let right = match bitwise_integer(&evaluate(&args[1], cells)?, name) {
        Ok(value) => value,
        Err(error) => return Ok(error),
    };
    let result = match name {
        "BITAND" => left & right,
        "BITOR" => left | right,
        "BITXOR" => left ^ right,
        _ => unreachable!(),
    };
    Ok(Variant::Integer(result as i64))
}

pub(super) fn func_bitshift(
    args: &[FormulaExpr],
    cells: &CellMap,
    left: bool,
) -> Result<Variant, String> {
    let name = if left { "BITLSHIFT" } else { "BITRSHIFT" };
    if args.len() != 2 {
        return Err(format!("{name} requires 2 arguments"));
    }
    let number = match bitwise_integer(&evaluate(&args[0], cells)?, name) {
        Ok(value) => value,
        Err(error) => return Ok(error),
    };
    let shift_value = match to_float(&evaluate(&args[1], cells)?) {
        Ok(value) => value,
        Err(_) => return Ok(Variant::Error(ExcelError::Value)),
    };
    if !shift_value.is_finite() || shift_value.trunc() != shift_value || shift_value.abs() > 53.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let shift = shift_value as i32;
    let effective_left = if shift < 0 { !left } else { left };
    let amount = shift.unsigned_abs();
    if effective_left && (amount >= 48 || number > (MAX_BITWISE_VALUE >> amount)) {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let result = if effective_left {
        number << amount
    } else {
        number >> amount
    };
    if result > MAX_BITWISE_VALUE {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Integer(result as i64))
}

pub(super) fn func_delta(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() || args.len() > 2 {
        return Err("DELTA requires 1 or 2 arguments".into());
    }
    let left = to_float(&evaluate(&args[0], cells)?)?;
    let right = if args.len() == 2 {
        to_float(&evaluate(&args[1], cells)?)?
    } else {
        0.0
    };
    if !left.is_finite() || !right.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Integer((left == right) as i64))
}

pub(super) fn func_gestep(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() || args.len() > 2 {
        return Err("GESTEP requires 1 or 2 arguments".into());
    }
    let number = to_float(&evaluate(&args[0], cells)?)?;
    let step = if args.len() == 2 {
        to_float(&evaluate(&args[1], cells)?)?
    } else {
        0.0
    };
    if !number.is_finite() || !step.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Integer((number >= step) as i64))
}

pub(super) fn func_erf(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() || args.len() > 2 {
        return Err("ERF requires 1 or 2 arguments".into());
    }
    let lower = to_float(&evaluate(&args[0], cells)?)?;
    let result = if args.len() == 2 {
        let upper = to_float(&evaluate(&args[1], cells)?)?;
        stat_erf(upper) - stat_erf(lower)
    } else {
        stat_erf(lower)
    };
    if !result.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(result))
}

pub(super) fn func_erfc(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("ERFC requires 1 argument".into());
    }
    let value = to_float(&evaluate(&args[0], cells)?)?;
    let result = stat_erfc(value);
    if !result.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(result))
}

pub(super) fn func_bessel(
    args: &[FormulaExpr],
    cells: &CellMap,
    modified: bool,
) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err(format!(
            "{} requires 2 arguments",
            if modified { "BESSELI" } else { "BESSELJ" }
        ));
    }
    let x = to_float(&evaluate(&args[0], cells)?)?;
    let order = to_float(&evaluate(&args[1], cells)?)?;
    if !x.is_finite() || !order.is_finite() || order < 0.0 || order.fract() != 0.0 || order > 100.0
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let order = order as usize;
    let result = bessel_first_kind(x, order, modified)?;
    Ok(as_integer_if_whole(result))
}

/// J of `x` too large for the power series, whose terms cancel there: the
/// integral (1/pi) int_0^pi cos(order*t - x sin t) dt by the trapezoidal rule,
/// which converges once there are more points than `x` and `order`.
fn bessel_j_integral(x: f64, order: usize) -> Result<f64, String> {
    if x.abs() > 1e6 {
        return Err("BESSELJ: argument is too large".to_string());
    }
    let points = x.abs() as usize + order + 64;
    let step = std::f64::consts::PI / points as f64;
    let at = |i: usize| {
        let t = i as f64 * step;
        (order as f64 * t - x * t.sin()).cos()
    };
    let inner: f64 = (1..points).map(at).sum();
    Ok((inner + (at(0) + at(points)) / 2.0) / points as f64)
}

pub(super) fn bessel_first_kind(x: f64, order: usize, modified: bool) -> Result<f64, String> {
    if !modified && x.abs() > 17.0 {
        return bessel_j_integral(x, order);
    }
    let mut factorial = 1.0;
    for value in 2..=order {
        factorial *= value as f64;
    }
    let mut term = (x / 2.0).powi(order as i32) / factorial;
    let x_squared_quarter = x * x / 4.0;
    let mut result = 0.0;
    for m in 0..10_000_u32 {
        let signed_term = if modified || m % 2 == 0 { term } else { -term };
        result += signed_term;
        if !result.is_finite() {
            return Err("Bessel series overflow".to_string());
        }
        let next = term * x_squared_quarter / ((m + 1) as f64 * (m as usize + order + 1) as f64);
        if next.abs() <= 1e-15 * result.abs().max(1.0) {
            break;
        }
        term = next;
    }
    Ok(result)
}

pub(super) fn func_bessel_second_kind(
    args: &[FormulaExpr],
    cells: &CellMap,
    modified: bool,
) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err(format!(
            "{} requires 2 arguments",
            if modified { "BESSELK" } else { "BESSELY" }
        ));
    }
    let x = to_float(&evaluate(&args[0], cells)?)?;
    let order = to_float(&evaluate(&args[1], cells)?)?;
    if !x.is_finite()
        || !order.is_finite()
        || x <= 0.0
        || order < 0.0
        || order.fract() != 0.0
        || order > 100.0
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let order = order as usize;
    let result = if modified {
        bessel_k(x, order)
    } else {
        bessel_y(x, order)
    }?;
    if result.is_finite() {
        Ok(as_integer_if_whole(result))
    } else {
        Ok(Variant::Error(ExcelError::Num))
    }
}

/// Y0 or Y1 of a large `x`, from the integral
/// (1/pi) int_0^pi sin(x sin t - n t) dt
/// minus (1/pi) int_0^inf (e^(n t) + (-1)^n e^(-n t)) e^(-x sinh t) dt
/// both by Simpson's rule.
fn bessel_y_integral(x: f64, order: usize) -> f64 {
    let n = order as f64;
    let simpson = |end: f64, steps: usize, f: &dyn Fn(f64) -> f64| {
        let step = end / steps as f64;
        let inner: f64 = (1..steps)
            .map(|i| f(i as f64 * step) * if i % 2 == 1 { 4.0 } else { 2.0 })
            .sum();
        (inner + f(0.0) + f(end)) * step / 3.0
    };
    let steps = 4 * (x as usize + 64) * 8;
    let first = simpson(std::f64::consts::PI, steps, &|t| {
        (x * t.sin() - n * t).sin()
    });
    let sign = if order.is_multiple_of(2) { 1.0 } else { -1.0 };
    // Past `end` the integrand is below e^-40.
    let end = (45.0 / x).asinh();
    let second = simpson(end, 4000, &|t| {
        ((n * t).exp() + sign * (-n * t).exp()) * (-x * t.sinh()).exp()
    });
    (first - second) / std::f64::consts::PI
}

pub(super) fn bessel_y(x: f64, order: usize) -> Result<f64, String> {
    if x > 17.0 {
        if x > 1e5 {
            return Err("BESSELY: argument is too large".to_string());
        }
        let (mut previous, mut current) = (bessel_y_integral(x, 0), bessel_y_integral(x, 1));
        if order == 0 {
            return Ok(previous);
        }
        for n in 1..order {
            (previous, current) = (current, 2.0 * n as f64 / x * current - previous);
        }
        return Ok(current);
    }
    let j0 = bessel_first_kind(x, 0, false)?;
    let j1 = bessel_first_kind(x, 1, false)?;
    let a = (x / 2.0).ln() + std::f64::consts::EULER_GAMMA;
    let mut term = x * x / 4.0;
    let mut harmonic = 1.0;
    let mut sum = 0.0;
    let mut derivative_sum = 0.0;
    for m in 1..=10_000_u32 {
        let signed = if m % 2 == 1 { term } else { -term };
        sum += harmonic * signed;
        derivative_sum += (2.0 * m as f64 / x) * harmonic * signed;
        if signed.abs() <= 1e-15 * sum.abs().max(1.0) {
            break;
        }
        term *= x * x / (4.0 * (m + 1) as f64 * (m + 1) as f64);
        harmonic += 1.0 / (m + 1) as f64;
    }
    let factor = 2.0 / std::f64::consts::PI;
    let y0 = factor * (a * j0 + sum);
    if order == 0 {
        return Ok(y0);
    }
    let y1 = -factor * (j0 / x - a * j1 + derivative_sum);
    if order == 1 {
        return Ok(y1);
    }
    let mut previous = y0;
    let mut current = y1;
    for n in 1..order {
        let next = 2.0 * n as f64 / x * current - previous;
        previous = current;
        current = next;
    }
    Ok(current)
}

/// K0 or K1 of an `x` past the reach of the series, from the integral
/// int_0^inf e^(-x cosh t) cosh(n t) dt by the trapezoidal rule.
fn bessel_k_integral(x: f64, order: usize) -> f64 {
    // Past `end` the integrand is below e^-45 of its value at 0.
    let end = (1.0 + 50.0 / x).acosh();
    let step = end / 200.0;
    let at = |i: usize| {
        let t = i as f64 * step;
        (-x * t.cosh()).exp() * (order as f64 * t).cosh()
    };
    ((1..=200).map(at).sum::<f64>() + at(0) / 2.0) * step
}

pub(super) fn bessel_k(x: f64, order: usize) -> Result<f64, String> {
    if x > 2.0 {
        let (mut previous, mut current) = (bessel_k_integral(x, 0), bessel_k_integral(x, 1));
        if order == 0 {
            return Ok(previous);
        }
        for n in 1..order {
            (previous, current) = (current, 2.0 * n as f64 / x * current + previous);
        }
        return Ok(current);
    }
    let i0 = bessel_first_kind(x, 0, true)?;
    let i1 = bessel_first_kind(x, 1, true)?;
    let a = (x / 2.0).ln() + std::f64::consts::EULER_GAMMA;
    let mut term = x * x / 4.0;
    let mut harmonic = 1.0;
    let mut sum = 0.0;
    let mut derivative_sum = 0.0;
    for m in 1..=10_000_u32 {
        sum += harmonic * term;
        derivative_sum += (2.0 * m as f64 / x) * harmonic * term;
        if term.abs() <= 1e-15 * sum.abs().max(1.0) {
            break;
        }
        term *= x * x / (4.0 * (m + 1) as f64 * (m + 1) as f64);
        harmonic += 1.0 / (m + 1) as f64;
    }
    let k0 = -a * i0 + sum;
    if order == 0 {
        return Ok(k0);
    }
    let k1 = i0 / x + a * i1 - derivative_sum;
    if order == 1 {
        return Ok(k1);
    }
    let mut previous = k0;
    let mut current = k1;
    for n in 1..order {
        let next = 2.0 * n as f64 / x * current + previous;
        previous = current;
        current = next;
    }
    Ok(current)
}

pub(super) fn radix_limits(base: u32) -> (usize, u32, i64, i64) {
    match base {
        2 => (10, 10, -512, 511),
        8 => (10, 30, -(1i64 << 29), (1i64 << 29) - 1),
        16 => (10, 40, -(1i64 << 39), (1i64 << 39) - 1),
        _ => unreachable!(),
    }
}

pub(super) fn radix_digit(value: char) -> Option<u32> {
    value.to_digit(16)
}

pub(super) fn parse_radix_value(value: &Variant, base: u32) -> Result<i64, Variant> {
    let text = to_str(value);
    let text = text.trim();
    let (max_digits, bits, min_value, max_value) = radix_limits(base);
    if text.is_empty() {
        return Err(Variant::Error(ExcelError::Num));
    }
    let (negative, digits) = if let Some(rest) = text.strip_prefix('-') {
        (true, rest)
    } else {
        (false, text)
    };
    if digits.is_empty() || digits.len() > max_digits {
        return Err(Variant::Error(ExcelError::Num));
    }
    let mut magnitude = 0u64;
    for digit in digits.chars() {
        let digit = match radix_digit(digit.to_ascii_uppercase()) {
            Some(digit) if digit < base => digit as u64,
            _ => return Err(Variant::Error(ExcelError::Num)),
        };
        magnitude = match magnitude
            .checked_mul(base as u64)
            .and_then(|value| value.checked_add(digit))
        {
            Some(value) => value,
            None => return Err(Variant::Error(ExcelError::Num)),
        };
    }
    if negative {
        let signed = -(magnitude as i128);
        if signed < min_value as i128 {
            return Err(Variant::Error(ExcelError::Num));
        }
        return Ok(signed as i64);
    }
    // Excel uses a fixed-width two's-complement representation for a
    // max-width negative input (10 binary/octal/hex digits).
    let first_digit = radix_digit(digits.chars().next().unwrap().to_ascii_uppercase()).unwrap();
    if digits.len() == max_digits && first_digit >= base / 2 {
        let signed = magnitude as i128 - (1i128 << bits);
        if signed < min_value as i128 || signed > max_value as i128 {
            return Err(Variant::Error(ExcelError::Num));
        }
        Ok(signed as i64)
    } else if magnitude > max_value as u64 {
        Err(Variant::Error(ExcelError::Num))
    } else {
        Ok(magnitude as i64)
    }
}

pub(super) fn format_radix_value(
    value: i64,
    base: u32,
    places: Option<usize>,
) -> Result<Variant, String> {
    let (max_digits, bits, min_value, max_value) = radix_limits(base);
    if value < min_value || value > max_value {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let negative = value < 0;
    let magnitude = if negative {
        ((1i128 << bits) + value as i128) as u64
    } else {
        value as u64
    };
    let mut digits = if magnitude == 0 {
        String::from("0")
    } else {
        let mut reversed = String::new();
        let mut remaining = magnitude;
        while remaining != 0 {
            let digit = (remaining % base as u64) as u32;
            reversed.push(
                std::char::from_digit(digit, base)
                    .unwrap()
                    .to_ascii_uppercase(),
            );
            remaining /= base as u64;
        }
        reversed.chars().rev().collect()
    };
    let required_digits = if negative { max_digits } else { digits.len() };
    if let Some(places) = places {
        if places == 0 || places < required_digits || places > max_digits {
            return Ok(Variant::Error(ExcelError::Num));
        }
        digits = format!("{digits:0>places$}");
    } else if negative {
        digits = format!("{digits:0>max_digits$}");
    }
    Ok(Variant::Str(digits.into()))
}

pub(super) fn optional_places(
    args: &[FormulaExpr],
    cells: &CellMap,
) -> Result<Option<usize>, String> {
    if args.len() < 2 {
        return Ok(None);
    }
    let places = to_float(&evaluate(&args[1], cells)?)?;
    if !places.is_finite() || places < 0.0 || places.fract() != 0.0 {
        return Ok(Some(usize::MAX));
    }
    Ok(Some(places as usize))
}

pub(super) fn func_dec_to_radix(
    args: &[FormulaExpr],
    cells: &CellMap,
    base: u32,
) -> Result<Variant, String> {
    if args.is_empty() || args.len() > 2 {
        return Err(format!("DEC2{base} requires 1 or 2 arguments"));
    }
    let number = to_float(&evaluate(&args[0], cells)?)?;
    let (_, _, min_value, max_value) = radix_limits(base);
    if !number.is_finite() || number.trunc() < min_value as f64 || number.trunc() > max_value as f64
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let places = optional_places(args, cells)?;
    if places == Some(usize::MAX) {
        return Ok(Variant::Error(ExcelError::Num));
    }
    format_radix_value(number.trunc() as i64, base, places)
}

pub(super) fn func_radix_to_dec(
    args: &[FormulaExpr],
    cells: &CellMap,
    base: u32,
) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err(format!("{base}2DEC requires 1 argument"));
    }
    match parse_radix_value(&evaluate(&args[0], cells)?, base) {
        Ok(value) => Ok(Variant::Integer(value)),
        Err(error) => Ok(error),
    }
}

pub(super) fn func_radix_to_radix(
    args: &[FormulaExpr],
    cells: &CellMap,
    source_base: u32,
    target_base: u32,
) -> Result<Variant, String> {
    if args.is_empty() || args.len() > 2 {
        return Err("base conversion requires 1 or 2 arguments".into());
    }
    let value = match parse_radix_value(&evaluate(&args[0], cells)?, source_base) {
        Ok(value) => value,
        Err(error) => return Ok(error),
    };
    let places = optional_places(args, cells)?;
    if places == Some(usize::MAX) {
        return Ok(Variant::Error(ExcelError::Num));
    }
    format_radix_value(value, target_base, places)
}

#[derive(Clone, Copy)]
pub(super) struct UnitDef {
    pub(super) category: &'static str,
    pub(super) scale: f64,
    pub(super) offset: f64,
}

pub(super) fn unit_def(unit: &str) -> Option<UnitDef> {
    let unit = unit.to_ascii_lowercase().replace('^', "");
    let unit = unit.as_str();
    let def = match unit {
        "m" | "meter" | "meters" => UnitDef {
            category: "length",
            scale: 1.0,
            offset: 0.0,
        },
        "km" | "kilometer" | "kilometers" => UnitDef {
            category: "length",
            scale: 1_000.0,
            offset: 0.0,
        },
        "cm" | "centimeter" | "centimeters" => UnitDef {
            category: "length",
            scale: 0.01,
            offset: 0.0,
        },
        "mm" | "millimeter" | "millimeters" => UnitDef {
            category: "length",
            scale: 0.001,
            offset: 0.0,
        },
        "um" | "micron" | "microns" => UnitDef {
            category: "length",
            scale: 1e-6,
            offset: 0.0,
        },
        "in" | "inch" | "inches" => UnitDef {
            category: "length",
            scale: 0.0254,
            offset: 0.0,
        },
        "ft" | "foot" | "feet" => UnitDef {
            category: "length",
            scale: 0.3048,
            offset: 0.0,
        },
        "yd" | "yard" | "yards" => UnitDef {
            category: "length",
            scale: 0.9144,
            offset: 0.0,
        },
        "mi" | "mile" | "miles" => UnitDef {
            category: "length",
            scale: 1_609.344,
            offset: 0.0,
        },
        "nmi" | "nauticalmile" | "nauticalmiles" => UnitDef {
            category: "length",
            scale: 1_852.0,
            offset: 0.0,
        },
        "ang" | "angstrom" | "angstroms" => UnitDef {
            category: "length",
            scale: 1e-10,
            offset: 0.0,
        },
        "pica" | "picas" => UnitDef {
            category: "length",
            scale: 0.0003528,
            offset: 0.0,
        },
        "g" | "gram" | "grams" => UnitDef {
            category: "mass",
            scale: 0.001,
            offset: 0.0,
        },
        "kg" | "kilogram" | "kilograms" => UnitDef {
            category: "mass",
            scale: 1.0,
            offset: 0.0,
        },
        "mg" | "milligram" | "milligrams" => UnitDef {
            category: "mass",
            scale: 1e-6,
            offset: 0.0,
        },
        "lbm" | "lb" | "pound" | "pounds" => UnitDef {
            category: "mass",
            scale: 0.45359237,
            offset: 0.0,
        },
        "ozm" | "oz" | "ounce" | "ounces" => UnitDef {
            category: "mass",
            scale: 0.028349523125,
            offset: 0.0,
        },
        "stone" | "st" => UnitDef {
            category: "mass",
            scale: 6.35029318,
            offset: 0.0,
        },
        "ton" | "tonne" | "tonnes" => UnitDef {
            category: "mass",
            scale: 1_000.0,
            offset: 0.0,
        },
        "u" | "amu" => UnitDef {
            category: "mass",
            scale: 1.66053906660e-27,
            offset: 0.0,
        },
        "s" | "sec" | "second" | "seconds" => UnitDef {
            category: "time",
            scale: 1.0,
            offset: 0.0,
        },
        "min" | "minute" | "minutes" => UnitDef {
            category: "time",
            scale: 60.0,
            offset: 0.0,
        },
        "h" | "hr" | "hour" | "hours" => UnitDef {
            category: "time",
            scale: 3_600.0,
            offset: 0.0,
        },
        "d" | "day" | "days" => UnitDef {
            category: "time",
            scale: 86_400.0,
            offset: 0.0,
        },
        "week" | "weeks" => UnitDef {
            category: "time",
            scale: 604_800.0,
            offset: 0.0,
        },
        "m2" | "squaremeter" | "squaremeters" => UnitDef {
            category: "area",
            scale: 1.0,
            offset: 0.0,
        },
        "km2" | "squarekilometer" | "squarekilometers" => UnitDef {
            category: "area",
            scale: 1e6,
            offset: 0.0,
        },
        "cm2" | "squarecentimeter" | "squarecentimeters" => UnitDef {
            category: "area",
            scale: 1e-4,
            offset: 0.0,
        },
        "ft2" | "squarefoot" | "squarefeet" => UnitDef {
            category: "area",
            scale: 0.09290304,
            offset: 0.0,
        },
        "in2" | "squareinch" | "squareinches" => UnitDef {
            category: "area",
            scale: 0.00064516,
            offset: 0.0,
        },
        "acre" | "acres" => UnitDef {
            category: "area",
            scale: 4_046.8564224,
            offset: 0.0,
        },
        "ha" | "hectare" | "hectares" => UnitDef {
            category: "area",
            scale: 10_000.0,
            offset: 0.0,
        },
        "l" | "liter" | "liters" | "litre" | "litres" => UnitDef {
            category: "volume",
            scale: 0.001,
            offset: 0.0,
        },
        "ml" | "milliliter" | "milliliters" | "millilitre" | "millilitres" => UnitDef {
            category: "volume",
            scale: 1e-6,
            offset: 0.0,
        },
        "m3" | "cubicmeter" | "cubicmeters" => UnitDef {
            category: "volume",
            scale: 1.0,
            offset: 0.0,
        },
        "cm3" | "cubiccentimeter" | "cubiccentimeters" => UnitDef {
            category: "volume",
            scale: 1e-6,
            offset: 0.0,
        },
        "gal" | "gallon" | "gallons" => UnitDef {
            category: "volume",
            scale: 0.003785411784,
            offset: 0.0,
        },
        "qt" | "quart" | "quarts" => UnitDef {
            category: "volume",
            scale: 0.000946352946,
            offset: 0.0,
        },
        "pt" | "pint" | "pints" => UnitDef {
            category: "volume",
            scale: 0.000473176473,
            offset: 0.0,
        },
        "cup" | "cups" => UnitDef {
            category: "volume",
            scale: 0.0002365882365,
            offset: 0.0,
        },
        "tsp" | "teaspoon" | "teaspoons" => UnitDef {
            category: "volume",
            scale: 4.92892159375e-6,
            offset: 0.0,
        },
        "tbsp" | "tbs" | "tablespoon" | "tablespoons" => UnitDef {
            category: "volume",
            scale: 1.478676478125e-5,
            offset: 0.0,
        },
        "in3" | "cubicinch" | "cubicinches" => UnitDef {
            category: "volume",
            scale: 1.6387064e-5,
            offset: 0.0,
        },
        "ft3" | "cubicfoot" | "cubicfeet" => UnitDef {
            category: "volume",
            scale: 0.028316846592,
            offset: 0.0,
        },
        "yd3" | "cubicyard" | "cubicyards" => UnitDef {
            category: "volume",
            scale: 0.764554857984,
            offset: 0.0,
        },
        "n" | "force_n" | "newton" | "newtons" => UnitDef {
            category: "force",
            scale: 1.0,
            offset: 0.0,
        },
        "dyn" | "dyne" | "dynes" => UnitDef {
            category: "force",
            scale: 1e-5,
            offset: 0.0,
        },
        "lbf" | "poundforce" => UnitDef {
            category: "force",
            scale: 4.4482216152605,
            offset: 0.0,
        },
        "pa" | "pascal" | "pascals" => UnitDef {
            category: "pressure",
            scale: 1.0,
            offset: 0.0,
        },
        "kpa" => UnitDef {
            category: "pressure",
            scale: 1_000.0,
            offset: 0.0,
        },
        "bar" => UnitDef {
            category: "pressure",
            scale: 100_000.0,
            offset: 0.0,
        },
        "atm" | "atmosphere" | "atmospheres" => UnitDef {
            category: "pressure",
            scale: 101_325.0,
            offset: 0.0,
        },
        "psi" => UnitDef {
            category: "pressure",
            scale: 6_894.757293168,
            offset: 0.0,
        },
        "mmhg" => UnitDef {
            category: "pressure",
            scale: 133.322387415,
            offset: 0.0,
        },
        "torr" => UnitDef {
            category: "pressure",
            scale: 133.322368421,
            offset: 0.0,
        },
        "j" | "joule" | "joules" => UnitDef {
            category: "energy",
            scale: 1.0,
            offset: 0.0,
        },
        "kj" => UnitDef {
            category: "energy",
            scale: 1_000.0,
            offset: 0.0,
        },
        "cal" | "calorie" | "calories" => UnitDef {
            category: "energy",
            scale: 4.184,
            offset: 0.0,
        },
        "kcal" => UnitDef {
            category: "energy",
            scale: 4_184.0,
            offset: 0.0,
        },
        "wh" => UnitDef {
            category: "energy",
            scale: 3_600.0,
            offset: 0.0,
        },
        "kwh" => UnitDef {
            category: "energy",
            scale: 3_600_000.0,
            offset: 0.0,
        },
        "btu" => UnitDef {
            category: "energy",
            scale: 1_055.05585262,
            offset: 0.0,
        },
        "ev" | "electronvolt" | "electronvolts" => UnitDef {
            category: "energy",
            scale: 1.602176634e-19,
            offset: 0.0,
        },
        "hz" | "hertz" => UnitDef {
            category: "frequency",
            scale: 1.0,
            offset: 0.0,
        },
        "khz" => UnitDef {
            category: "frequency",
            scale: 1e3,
            offset: 0.0,
        },
        "mhz" => UnitDef {
            category: "frequency",
            scale: 1e6,
            offset: 0.0,
        },
        "ghz" => UnitDef {
            category: "frequency",
            scale: 1e9,
            offset: 0.0,
        },
        "bit" | "bits" => UnitDef {
            category: "information",
            scale: 1.0,
            offset: 0.0,
        },
        "byte" | "bytes" => UnitDef {
            category: "information",
            scale: 8.0,
            offset: 0.0,
        },
        "kbit" => UnitDef {
            category: "information",
            scale: 1e3,
            offset: 0.0,
        },
        "kbyte" => UnitDef {
            category: "information",
            scale: 8e3,
            offset: 0.0,
        },
        "w" | "watt" | "watts" => UnitDef {
            category: "power",
            scale: 1.0,
            offset: 0.0,
        },
        "kw" => UnitDef {
            category: "power",
            scale: 1_000.0,
            offset: 0.0,
        },
        "mw" => UnitDef {
            category: "power",
            scale: 1_000_000.0,
            offset: 0.0,
        },
        "horsepower" => UnitDef {
            category: "power",
            scale: 745.699871582,
            offset: 0.0,
        },
        "m/s" | "mps" => UnitDef {
            category: "speed",
            scale: 1.0,
            offset: 0.0,
        },
        "km/h" | "kph" => UnitDef {
            category: "speed",
            scale: 1.0 / 3.6,
            offset: 0.0,
        },
        "mph" => UnitDef {
            category: "speed",
            scale: 0.44704,
            offset: 0.0,
        },
        "knot" | "knots" => UnitDef {
            category: "speed",
            scale: 0.514444444444,
            offset: 0.0,
        },
        "c" | "celsius" => UnitDef {
            category: "temperature",
            scale: 1.0,
            offset: 0.0,
        },
        "f" | "fahrenheit" => UnitDef {
            category: "temperature",
            scale: 5.0 / 9.0,
            offset: -32.0,
        },
        "k" | "kelvin" => UnitDef {
            category: "temperature",
            scale: 1.0,
            offset: -273.15,
        },
        _ => return None,
    };
    Some(def)
}

pub(super) fn func_convert(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("CONVERT requires 3 arguments".into());
    }
    let value = to_float(&evaluate(&args[0], cells)?)?;
    let from = to_str(&evaluate(&args[1], cells)?);
    let to = to_str(&evaluate(&args[2], cells)?);
    let lookup = |name: &str| super::units::excel_unit(name).or_else(|| unit_def(name));
    let from_def = match lookup(&from) {
        Some(def) => def,
        None => return Ok(Variant::Error(ExcelError::NA)),
    };
    let to_def = match lookup(&to) {
        Some(def) => def,
        None => return Ok(Variant::Error(ExcelError::NA)),
    };
    if from_def.category != to_def.category {
        return Ok(Variant::Error(ExcelError::NA));
    }
    if !value.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let base_value = (value + from_def.offset) * from_def.scale;
    let result = base_value / to_def.scale - to_def.offset;
    if !result.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(as_integer_if_whole(result))
}

/// ROMAN's text. A higher `form` allows more subtractive pairs: VL and LD
/// (1), XD and IL (2), VM (3), IM (4).
pub(super) fn roman_value(number: i64, form: i64) -> String {
    const CHARS: [char; 7] = ['M', 'D', 'C', 'L', 'X', 'V', 'I'];
    const VALUES: [i64; 7] = [1000, 500, 100, 50, 10, 5, 1];
    let mut rest = number;
    let mut result = String::new();
    // Thousands, hundreds, tens and ones.
    for decade in 0..4 {
        let mut index = 2 * decade;
        let digit = rest / VALUES[index];
        if digit % 5 == 4 {
            let larger = if digit == 4 { index - 1 } else { index - 2 };
            for _ in 0..form {
                if index >= 6 || VALUES[larger] - VALUES[index + 1] > rest {
                    break;
                }
                index += 1;
            }
            result.push(CHARS[index]);
            result.push(CHARS[larger]);
            rest += VALUES[index] - VALUES[larger];
        } else {
            if digit > 4 {
                result.push(CHARS[index - 1]);
            }
            for _ in 0..digit % 5 {
                result.push(CHARS[index]);
            }
            rest %= VALUES[index];
        }
    }
    result
}

pub(super) fn func_roman(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() || args.len() > 2 {
        return Err("ROMAN requires 1 or 2 arguments".into());
    }
    let number = to_float(&evaluate(&args[0], cells)?)?.trunc();
    if !number.is_finite() || !(0.0..=3999.0).contains(&number) {
        return Ok(Variant::Error(ExcelError::Value));
    }
    let mut form = 0;
    if args.len() == 2 {
        // TRUE is the classic form and FALSE the most concise.
        form = match evaluate(&args[1], cells)? {
            Variant::Boolean(classic) => i64::from(!classic) * 4,
            value => to_float(&value)? as i64,
        };
        if !(0..=4).contains(&form) {
            return Ok(Variant::Error(ExcelError::Value));
        }
    }
    Ok(Variant::Str(roman_value(number as i64, form).into()))
}

pub(super) fn roman_digit(value: char) -> Option<i64> {
    match value {
        'I' => Some(1),
        'V' => Some(5),
        'X' => Some(10),
        'L' => Some(50),
        'C' => Some(100),
        'D' => Some(500),
        'M' => Some(1000),
        _ => None,
    }
}

pub(super) fn func_arabic(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("ARABIC requires 1 argument".into());
    }
    let text = to_str(&evaluate(&args[0], cells)?).to_ascii_uppercase();
    if text.is_empty() {
        return Ok(Variant::Integer(0));
    }
    let digits: Vec<i64> = match text.chars().map(roman_digit).collect() {
        Some(digits) => digits,
        None => return Ok(Variant::Error(ExcelError::Value)),
    };
    let mut total = 0;
    for i in 0..digits.len() {
        total += if i + 1 < digits.len() && digits[i] < digits[i + 1] {
            -digits[i]
        } else {
            digits[i]
        };
    }
    let forms = (0..=4).any(|form| roman_value(total, form) == text);
    if !(1..=3999).contains(&total) || !forms {
        return Ok(Variant::Error(ExcelError::Value));
    }
    Ok(Variant::Integer(total))
}

#[derive(Clone, Copy)]
pub(super) struct ComplexValue {
    pub(super) re: f64,
    pub(super) im: f64,
}

pub(super) fn parse_complex(text: &str) -> Result<ComplexValue, String> {
    let normalized = text.trim().replace(' ', "");
    if normalized.is_empty() {
        return Err("complex value is empty".into());
    }
    let (body, has_suffix) = match normalized.chars().last() {
        Some('i' | 'j') => (&normalized[..normalized.len() - 1], true),
        _ => (normalized.as_str(), false),
    };
    if !has_suffix {
        return Ok(ComplexValue {
            re: body
                .parse()
                .map_err(|_| "invalid complex real part".to_string())?,
            im: 0.0,
        });
    }
    if body.is_empty() || body == "+" {
        return Ok(ComplexValue { re: 0.0, im: 1.0 });
    }
    if body == "-" {
        return Ok(ComplexValue { re: 0.0, im: -1.0 });
    }
    let split = body
        .char_indices()
        .skip(1)
        .find(|(_, ch)| *ch == '+' || *ch == '-')
        .map(|(index, _)| index);
    if let Some(index) = split {
        let re = body[..index]
            .parse()
            .map_err(|_| "invalid complex real part".to_string())?;
        let imaginary = &body[index..];
        let im = match imaginary {
            "+" => 1.0,
            "-" => -1.0,
            _ => imaginary
                .parse()
                .map_err(|_| "invalid complex imaginary part".to_string())?,
        };
        Ok(ComplexValue { re, im })
    } else {
        Ok(ComplexValue {
            re: 0.0,
            im: body
                .parse()
                .map_err(|_| "invalid complex imaginary part".to_string())?,
        })
    }
}

pub(super) fn complex_number(value: f64) -> String {
    if value == 0.0 {
        "0".into()
    } else {
        super::excel_num::number_to_text(value)
    }
}

pub(super) fn complex_text(value: ComplexValue, suffix: char) -> String {
    if value.im == 0.0 {
        return complex_number(value.re);
    }
    let imaginary = value.im.abs();
    let imaginary_text = if imaginary == 1.0 {
        suffix.to_string()
    } else {
        format!("{}{}", complex_number(imaginary), suffix)
    };
    if value.re == 0.0 {
        return if value.im < 0.0 {
            format!("-{}", imaginary_text)
        } else {
            imaginary_text
        };
    }
    format!(
        "{}{}{}",
        complex_number(value.re),
        if value.im < 0.0 { "-" } else { "+" },
        imaginary_text
    )
}

pub(super) fn complex_argument(
    expr: &FormulaExpr,
    cells: &CellMap,
    name: &str,
) -> Result<ComplexValue, String> {
    let value = evaluate(expr, cells)?;
    parse_complex(&to_str(&value)).map_err(|error| format!("{name}: {error}"))
}

pub(super) fn func_complex(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 || args.len() > 3 {
        return Err("COMPLEX requires 2 or 3 arguments".into());
    }
    let re = to_float(&evaluate(&args[0], cells)?)?;
    let im = to_float(&evaluate(&args[1], cells)?)?;
    let suffix = if args.len() == 3 {
        let value = to_str(&evaluate(&args[2], cells)?).to_ascii_lowercase();
        match value.as_str() {
            "i" => 'i',
            "j" => 'j',
            _ => return Err("COMPLEX: suffix must be i or j".into()),
        }
    } else {
        'i'
    };
    if !re.is_finite() || !im.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Str(
        complex_text(ComplexValue { re, im }, suffix).into(),
    ))
}

pub(super) fn func_imreal(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("IMREAL requires 1 argument".into());
    }
    Ok(as_integer_if_whole(
        complex_argument(&args[0], cells, "IMREAL")?.re,
    ))
}

pub(super) fn func_imaginary(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("IMAGINARY requires 1 argument".into());
    }
    Ok(as_integer_if_whole(
        complex_argument(&args[0], cells, "IMAGINARY")?.im,
    ))
}

pub(super) fn func_imargument(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("IMARGUMENT requires 1 argument".into());
    }
    let value = complex_argument(&args[0], cells, "IMARGUMENT")?;
    if value.re == 0.0 && value.im == 0.0 {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    Ok(Variant::Float(value.im.atan2(value.re)))
}

pub(super) fn func_imabs(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("IMABS requires 1 argument".into());
    }
    let value = complex_argument(&args[0], cells, "IMABS")?;
    Ok(as_integer_if_whole(value.re.hypot(value.im)))
}

pub(super) fn complex_suffix(expr: &FormulaExpr, cells: &CellMap) -> Result<char, String> {
    let text = to_str(&evaluate(expr, cells)?);
    Ok(match text.chars().last() {
        Some('j' | 'J') => 'j',
        _ => 'i',
    })
}

pub(super) fn func_imsum(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() {
        return Err("IMSUM requires at least 1 argument".into());
    }
    let suffix = complex_suffix(&args[0], cells)?;
    let mut result = ComplexValue { re: 0.0, im: 0.0 };
    for arg in args {
        let value = complex_argument(arg, cells, "IMSUM")?;
        result.re += value.re;
        result.im += value.im;
    }
    Ok(Variant::Str(complex_text(result, suffix).into()))
}

pub(super) fn func_imsub(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("IMSUB requires 2 arguments".into());
    }
    let suffix = complex_suffix(&args[0], cells)?;
    let left = complex_argument(&args[0], cells, "IMSUB")?;
    let right = complex_argument(&args[1], cells, "IMSUB")?;
    Ok(Variant::Str(
        complex_text(
            ComplexValue {
                re: left.re - right.re,
                im: left.im - right.im,
            },
            suffix,
        )
        .into(),
    ))
}

pub(super) fn func_improduct(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() {
        return Err("IMPRODUCT requires at least 1 argument".into());
    }
    let suffix = complex_suffix(&args[0], cells)?;
    let mut result = ComplexValue { re: 1.0, im: 0.0 };
    for arg in args {
        let value = complex_argument(arg, cells, "IMPRODUCT")?;
        result = ComplexValue {
            re: result.re * value.re - result.im * value.im,
            im: result.re * value.im + result.im * value.re,
        };
    }
    Ok(Variant::Str(complex_text(result, suffix).into()))
}

pub(super) fn func_imdiv(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("IMDIV requires 2 arguments".into());
    }
    let suffix = complex_suffix(&args[0], cells)?;
    let left = complex_argument(&args[0], cells, "IMDIV")?;
    let right = complex_argument(&args[1], cells, "IMDIV")?;
    let denominator = right.re * right.re + right.im * right.im;
    if denominator == 0.0 {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    Ok(Variant::Str(
        complex_text(
            ComplexValue {
                re: (left.re * right.re + left.im * right.im) / denominator,
                im: (left.im * right.re - left.re * right.im) / denominator,
            },
            suffix,
        )
        .into(),
    ))
}

pub(super) fn func_imconjugate(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("IMCONJUGATE requires 1 argument".into());
    }
    let suffix = complex_suffix(&args[0], cells)?;
    let value = complex_argument(&args[0], cells, "IMCONJUGATE")?;
    Ok(Variant::Str(
        complex_text(
            ComplexValue {
                re: value.re,
                im: -value.im,
            },
            suffix,
        )
        .into(),
    ))
}

pub(super) fn func_imexp(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("IMEXP requires 1 argument".into());
    }
    let suffix = complex_suffix(&args[0], cells)?;
    let value = complex_argument(&args[0], cells, "IMEXP")?;
    let scale = value.re.exp();
    Ok(Variant::Str(
        complex_text(
            ComplexValue {
                re: scale * value.im.cos(),
                im: scale * value.im.sin(),
            },
            suffix,
        )
        .into(),
    ))
}

pub(super) fn func_imln(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("IMLN requires 1 argument".into());
    }
    let suffix = complex_suffix(&args[0], cells)?;
    let value = complex_argument(&args[0], cells, "IMLN")?;
    if value.re == 0.0 && value.im == 0.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Str(
        complex_text(
            ComplexValue {
                re: value.re.hypot(value.im).ln(),
                im: value.im.atan2(value.re),
            },
            suffix,
        )
        .into(),
    ))
}

pub(super) fn func_imlog10(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("IMLOG10 requires 1 argument".into());
    }
    let suffix = complex_suffix(&args[0], cells)?;
    let value = complex_argument(&args[0], cells, "IMLOG10")?;
    if value.re == 0.0 && value.im == 0.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let scale = 10.0_f64.ln();
    Ok(Variant::Str(
        complex_text(
            ComplexValue {
                re: value.re.hypot(value.im).ln() / scale,
                im: value.im.atan2(value.re) / scale,
            },
            suffix,
        )
        .into(),
    ))
}

pub(super) fn func_imlog2(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("IMLOG2 requires 1 argument".into());
    }
    let suffix = complex_suffix(&args[0], cells)?;
    let value = complex_argument(&args[0], cells, "IMLOG2")?;
    let logarithm = complex_ln_value(value).map_err(|error| format!("IMLOG2: {error:?}"))?;
    let scale = 2.0_f64.ln();
    Ok(Variant::Str(
        complex_text(
            ComplexValue {
                re: logarithm.re / scale,
                im: logarithm.im / scale,
            },
            suffix,
        )
        .into(),
    ))
}

pub(super) fn func_imsqrt(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("IMSQRT requires 1 argument".into());
    }
    let suffix = complex_suffix(&args[0], cells)?;
    let value = complex_argument(&args[0], cells, "IMSQRT")?;
    let magnitude = value.re.hypot(value.im);
    // By the polar form, as Excel does: the square root of -1 keeps the
    // tiny real part of cos(π/2).
    let half = value.im.atan2(value.re) / 2.0;
    let re = magnitude.sqrt() * half.cos();
    let im = magnitude.sqrt() * half.sin();
    Ok(Variant::Str(
        complex_text(ComplexValue { re, im }, suffix).into(),
    ))
}

pub(super) fn func_impower(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("IMPOWER requires 2 arguments".into());
    }
    let suffix = complex_suffix(&args[0], cells)?;
    let base = complex_argument(&args[0], cells, "IMPOWER")?;
    let exponent = complex_argument(&args[1], cells, "IMPOWER")?;
    if base.re == 0.0 && base.im == 0.0 {
        if exponent.re > 0.0 && exponent.im == 0.0 {
            return Ok(Variant::Str("0".into()));
        }
        return Ok(Variant::Error(ExcelError::Num));
    }
    let ln_base = ComplexValue {
        re: base.re.hypot(base.im).ln(),
        im: base.im.atan2(base.re),
    };
    let log_product = ComplexValue {
        re: exponent.re * ln_base.re - exponent.im * ln_base.im,
        im: exponent.re * ln_base.im + exponent.im * ln_base.re,
    };
    let scale = log_product.re.exp();
    Ok(Variant::Str(
        complex_text(
            ComplexValue {
                re: scale * log_product.im.cos(),
                im: scale * log_product.im.sin(),
            },
            suffix,
        )
        .into(),
    ))
}

pub(super) fn complex_div_values(
    left: ComplexValue,
    right: ComplexValue,
) -> Result<ComplexValue, ExcelError> {
    let denominator = right.re * right.re + right.im * right.im;
    if denominator == 0.0 {
        return Err(ExcelError::DivZero);
    }
    Ok(ComplexValue {
        re: (left.re * right.re + left.im * right.im) / denominator,
        im: (left.im * right.re - left.re * right.im) / denominator,
    })
}

pub(super) fn func_imsin(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("IMSIN requires 1 argument".into());
    }
    let suffix = complex_suffix(&args[0], cells)?;
    let value = complex_argument(&args[0], cells, "IMSIN")?;
    Ok(Variant::Str(
        complex_text(
            ComplexValue {
                re: value.re.sin() * value.im.cosh(),
                im: value.re.cos() * value.im.sinh(),
            },
            suffix,
        )
        .into(),
    ))
}

pub(super) fn func_imcos(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("IMCOS requires 1 argument".into());
    }
    let suffix = complex_suffix(&args[0], cells)?;
    let value = complex_argument(&args[0], cells, "IMCOS")?;
    Ok(Variant::Str(
        complex_text(
            ComplexValue {
                re: value.re.cos() * value.im.cosh(),
                im: -value.re.sin() * value.im.sinh(),
            },
            suffix,
        )
        .into(),
    ))
}

pub(super) fn func_imtan(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("IMTAN requires 1 argument".into());
    }
    let suffix = complex_suffix(&args[0], cells)?;
    let value = complex_argument(&args[0], cells, "IMTAN")?;
    let (a, b) = (2.0 * value.re, 2.0 * value.im);
    let below = a.cos() + b.cosh();
    let result = ComplexValue {
        re: a.sin() / below,
        im: b.sinh() / below,
    };
    Ok(Variant::Str(complex_text(result, suffix).into()))
}

pub(super) fn func_imsinh(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("IMSINH requires 1 argument".into());
    }
    let suffix = complex_suffix(&args[0], cells)?;
    let value = complex_argument(&args[0], cells, "IMSINH")?;
    Ok(Variant::Str(
        complex_text(
            ComplexValue {
                re: value.re.sinh() * value.im.cos(),
                im: value.re.cosh() * value.im.sin(),
            },
            suffix,
        )
        .into(),
    ))
}

pub(super) fn func_imcosh(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("IMCOSH requires 1 argument".into());
    }
    let suffix = complex_suffix(&args[0], cells)?;
    let value = complex_argument(&args[0], cells, "IMCOSH")?;
    Ok(Variant::Str(
        complex_text(
            ComplexValue {
                re: value.re.cosh() * value.im.cos(),
                im: value.re.sinh() * value.im.sin(),
            },
            suffix,
        )
        .into(),
    ))
}

pub(super) fn func_imtanh(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("IMTANH requires 1 argument".into());
    }
    let suffix = complex_suffix(&args[0], cells)?;
    let value = complex_argument(&args[0], cells, "IMTANH")?;
    let sinh = ComplexValue {
        re: value.re.sinh() * value.im.cos(),
        im: value.re.cosh() * value.im.sin(),
    };
    let cosh = ComplexValue {
        re: value.re.cosh() * value.im.cos(),
        im: value.re.sinh() * value.im.sin(),
    };
    let result = complex_div_values(sinh, cosh).map_err(|error| format!("IMTANH: {error:?}"))?;
    Ok(Variant::Str(complex_text(result, suffix).into()))
}

pub(super) fn func_imsec(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("IMSEC requires 1 argument".into());
    }
    let suffix = complex_suffix(&args[0], cells)?;
    let value = complex_argument(&args[0], cells, "IMSEC")?;
    let below = (2.0 * value.re).cos() + (2.0 * value.im).cosh();
    let result = ComplexValue {
        re: 2.0 * value.re.cos() * value.im.cosh() / below,
        im: 2.0 * value.re.sin() * value.im.sinh() / below,
    };
    Ok(Variant::Str(complex_text(result, suffix).into()))
}

pub(super) fn func_imcsc(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("IMCSC requires 1 argument".into());
    }
    let suffix = complex_suffix(&args[0], cells)?;
    let value = complex_argument(&args[0], cells, "IMCSC")?;
    let sin = ComplexValue {
        re: value.re.sin() * value.im.cosh(),
        im: value.re.cos() * value.im.sinh(),
    };
    let result = complex_div_values(ComplexValue { re: 1.0, im: 0.0 }, sin)
        .map_err(|error| format!("IMCSC: {error:?}"))?;
    Ok(Variant::Str(complex_text(result, suffix).into()))
}

pub(super) fn func_imcot(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("IMCOT requires 1 argument".into());
    }
    let suffix = complex_suffix(&args[0], cells)?;
    let value = complex_argument(&args[0], cells, "IMCOT")?;
    let (a, b) = (2.0 * value.re, 2.0 * value.im);
    let below = b.cosh() - a.cos();
    if below == 0.0 {
        return Err("IMCOT: division by zero".into());
    }
    let result = ComplexValue {
        re: a.sin() / below,
        im: -b.sinh() / below,
    };
    Ok(Variant::Str(complex_text(result, suffix).into()))
}

pub(super) fn complex_sqrt_value(value: ComplexValue) -> ComplexValue {
    let magnitude = value.re.hypot(value.im);
    ComplexValue {
        re: ((magnitude + value.re) / 2.0).sqrt(),
        im: ((magnitude - value.re) / 2.0).sqrt().copysign(value.im),
    }
}

pub(super) fn complex_ln_value(value: ComplexValue) -> Result<ComplexValue, ExcelError> {
    if value.re == 0.0 && value.im == 0.0 {
        return Err(ExcelError::Num);
    }
    Ok(ComplexValue {
        re: value.re.hypot(value.im).ln(),
        im: value.im.atan2(value.re),
    })
}

pub(super) fn complex_mul_values(left: ComplexValue, right: ComplexValue) -> ComplexValue {
    ComplexValue {
        re: left.re * right.re - left.im * right.im,
        im: left.re * right.im + left.im * right.re,
    }
}

pub(super) fn func_imasin(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("IMASIN requires 1 argument".into());
    }
    let suffix = complex_suffix(&args[0], cells)?;
    let value = complex_argument(&args[0], cells, "IMASIN")?;
    let square = complex_mul_values(value, value);
    let root = complex_sqrt_value(ComplexValue {
        re: 1.0 - square.re,
        im: -square.im,
    });
    let logarithm = complex_ln_value(ComplexValue {
        re: root.re - value.im,
        im: root.im + value.re,
    })
    .map_err(|error| format!("IMASIN: {error:?}"))?;
    Ok(Variant::Str(
        complex_text(
            ComplexValue {
                re: logarithm.im,
                im: -logarithm.re,
            },
            suffix,
        )
        .into(),
    ))
}

pub(super) fn func_imacos(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("IMACOS requires 1 argument".into());
    }
    let suffix = complex_suffix(&args[0], cells)?;
    let value = complex_argument(&args[0], cells, "IMACOS")?;
    let square = complex_mul_values(value, value);
    let root = complex_sqrt_value(ComplexValue {
        re: 1.0 - square.re,
        im: -square.im,
    });
    let logarithm = complex_ln_value(ComplexValue {
        re: root.re - value.im,
        im: root.im + value.re,
    })
    .map_err(|error| format!("IMACOS: {error:?}"))?;
    Ok(Variant::Str(
        complex_text(
            ComplexValue {
                re: std::f64::consts::FRAC_PI_2 - logarithm.im,
                im: logarithm.re,
            },
            suffix,
        )
        .into(),
    ))
}

pub(super) fn func_imatan(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("IMATAN requires 1 argument".into());
    }
    let suffix = complex_suffix(&args[0], cells)?;
    let value = complex_argument(&args[0], cells, "IMATAN")?;
    let left = complex_ln_value(ComplexValue {
        re: 1.0 + value.im,
        im: -value.re,
    })
    .map_err(|error| format!("IMATAN: {error:?}"))?;
    let right = complex_ln_value(ComplexValue {
        re: 1.0 - value.im,
        im: value.re,
    })
    .map_err(|error| format!("IMATAN: {error:?}"))?;
    Ok(Variant::Str(
        complex_text(
            ComplexValue {
                re: -(left.im - right.im) / 2.0,
                im: (left.re - right.re) / 2.0,
            },
            suffix,
        )
        .into(),
    ))
}

pub(super) fn func_imacot(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("IMACOT requires 1 argument".into());
    }
    let suffix = complex_suffix(&args[0], cells)?;
    let value = complex_argument(&args[0], cells, "IMACOT")?;
    let left = complex_ln_value(ComplexValue {
        re: 1.0 + value.im,
        im: -value.re,
    })
    .map_err(|error| format!("IMACOT: {error:?}"))?;
    let right = complex_ln_value(ComplexValue {
        re: 1.0 - value.im,
        im: value.re,
    })
    .map_err(|error| format!("IMACOT: {error:?}"))?;
    Ok(Variant::Str(
        complex_text(
            ComplexValue {
                re: std::f64::consts::FRAC_PI_2 + (left.im - right.im) / 2.0,
                im: -(left.re - right.re) / 2.0,
            },
            suffix,
        )
        .into(),
    ))
}

pub(super) fn func_imasinh(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("IMASINH requires 1 argument".into());
    }
    let suffix = complex_suffix(&args[0], cells)?;
    let value = complex_argument(&args[0], cells, "IMASINH")?;
    let square = complex_mul_values(value, value);
    let root = complex_sqrt_value(ComplexValue {
        re: square.re + 1.0,
        im: square.im,
    });
    let logarithm = complex_ln_value(ComplexValue {
        re: value.re + root.re,
        im: value.im + root.im,
    })
    .map_err(|error| format!("IMASINH: {error:?}"))?;
    Ok(Variant::Str(complex_text(logarithm, suffix).into()))
}

pub(super) fn func_imacosh(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("IMACOSH requires 1 argument".into());
    }
    let suffix = complex_suffix(&args[0], cells)?;
    let value = complex_argument(&args[0], cells, "IMACOSH")?;
    let root_plus = complex_sqrt_value(ComplexValue {
        re: value.re + 1.0,
        im: value.im,
    });
    let root_minus = complex_sqrt_value(ComplexValue {
        re: value.re - 1.0,
        im: value.im,
    });
    let product = complex_mul_values(root_plus, root_minus);
    let logarithm = complex_ln_value(ComplexValue {
        re: value.re + product.re,
        im: value.im + product.im,
    })
    .map_err(|error| format!("IMACOSH: {error:?}"))?;
    Ok(Variant::Str(complex_text(logarithm, suffix).into()))
}

pub(super) fn func_imatanh(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("IMATANH requires 1 argument".into());
    }
    let suffix = complex_suffix(&args[0], cells)?;
    let value = complex_argument(&args[0], cells, "IMATANH")?;
    let left = complex_ln_value(ComplexValue {
        re: 1.0 + value.re,
        im: value.im,
    })
    .map_err(|error| format!("IMATANH: {error:?}"))?;
    let right = complex_ln_value(ComplexValue {
        re: 1.0 - value.re,
        im: -value.im,
    })
    .map_err(|error| format!("IMATANH: {error:?}"))?;
    Ok(Variant::Str(
        complex_text(
            ComplexValue {
                re: (left.re - right.re) / 2.0,
                im: (left.im - right.im) / 2.0,
            },
            suffix,
        )
        .into(),
    ))
}

pub(super) fn func_imsech(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("IMSECH requires 1 argument".into());
    }
    let suffix = complex_suffix(&args[0], cells)?;
    let value = complex_argument(&args[0], cells, "IMSECH")?;
    let cosh = ComplexValue {
        re: value.re.cosh() * value.im.cos(),
        im: value.re.sinh() * value.im.sin(),
    };
    let result = complex_div_values(ComplexValue { re: 1.0, im: 0.0 }, cosh)
        .map_err(|error| format!("IMSECH: {error:?}"))?;
    Ok(Variant::Str(complex_text(result, suffix).into()))
}

pub(super) fn func_imcsch(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("IMCSCH requires 1 argument".into());
    }
    let suffix = complex_suffix(&args[0], cells)?;
    let value = complex_argument(&args[0], cells, "IMCSCH")?;
    let sinh = ComplexValue {
        re: value.re.sinh() * value.im.cos(),
        im: value.re.cosh() * value.im.sin(),
    };
    let result = complex_div_values(ComplexValue { re: 1.0, im: 0.0 }, sinh)
        .map_err(|error| format!("IMCSCH: {error:?}"))?;
    Ok(Variant::Str(complex_text(result, suffix).into()))
}

pub(super) fn func_imcoth(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("IMCOTH requires 1 argument".into());
    }
    let suffix = complex_suffix(&args[0], cells)?;
    let value = complex_argument(&args[0], cells, "IMCOTH")?;
    let sinh = ComplexValue {
        re: value.re.sinh() * value.im.cos(),
        im: value.re.cosh() * value.im.sin(),
    };
    let cosh = ComplexValue {
        re: value.re.cosh() * value.im.cos(),
        im: value.re.sinh() * value.im.sin(),
    };
    let result = complex_div_values(cosh, sinh).map_err(|error| format!("IMCOTH: {error:?}"))?;
    Ok(Variant::Str(complex_text(result, suffix).into()))
}
