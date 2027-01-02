//! Number-to-text conversions with the exact results of JavaScript's
//! `String(x)`, `toFixed`, `toPrecision` and `toExponential`.
//!
//! Rust's formatter is exact too, but it rounds an exact tie to even where
//! ECMAScript rounds its magnitude up, and it lays exponents out differently.

/// Decimal digits and exponent of a finite, positive value: `d.ddd × 10^exp`.
struct Digits {
    digits: String,
    exp: i32,
}

fn split_scientific(text: &str) -> Digits {
    let (mantissa, exp) = text.split_once('e').expect("scientific notation");
    Digits {
        digits: mantissa.chars().filter(|c| *c != '.').collect(),
        exp: exp.parse().expect("exponent"),
    }
}

/// Whether `x` (finite, positive) lies exactly halfway between two decimals
/// with `places` digits after the point; `places` may be negative.
fn is_tie(x: f64, places: i32) -> bool {
    let bits = x.to_bits();
    let raw_exp = ((bits >> 52) & 0x7ff) as i32;
    let fraction = bits & ((1 << 52) - 1);
    let (mut odd, mut exp) = if raw_exp == 0 {
        (fraction, -1074)
    } else {
        (fraction | (1 << 52), raw_exp - 1075)
    };
    if odd == 0 {
        return false;
    }
    let zeros = odd.trailing_zeros();
    odd >>= zeros;
    exp += zeros as i32;
    // 2·x·10^places must be an odd integer.
    if exp + 1 + places != 0 {
        return false;
    }
    places >= 0
        || 5u64
            .checked_pow(places.unsigned_abs())
            .is_some_and(|p| odd % p == 0)
}

/// `digits` significant digits, ties away from zero.
fn significant(x: f64, digits: usize) -> Digits {
    let parsed = split_scientific(&format!("{x:.*e}", digits - 1));
    // The exponent of the value itself, before any carry from rounding.
    let exp = split_scientific(&format!("{x:e}")).exp;
    if is_tie(x, digits as i32 - 1 - exp) {
        return split_scientific(&format!("{:.*e}", digits - 1, x.next_up()));
    }
    parsed
}

fn non_finite(x: f64) -> Option<String> {
    if x.is_nan() {
        Some("NaN".into())
    } else if x.is_infinite() {
        Some(if x > 0.0 { "Infinity" } else { "-Infinity" }.into())
    } else {
        None
    }
}

fn with_point(digits: &str, int_len: usize) -> String {
    if digits.len() > int_len {
        format!("{}.{}", &digits[..int_len], &digits[int_len..])
    } else {
        digits.to_string()
    }
}

fn exponent_form(sign: &str, digits: &str, exp: i32) -> String {
    let exp_sign = if exp < 0 { '-' } else { '+' };
    format!("{sign}{}e{exp_sign}{}", with_point(digits, 1), exp.abs())
}

/// `String(x)`.
pub fn to_string(x: f64) -> String {
    if x == 0.0 {
        return "0".into();
    }
    if x.abs() < 1e15 && x.trunc() == x {
        return (x as i64).to_string();
    }
    if let Some(text) = non_finite(x) {
        return text;
    }
    let sign = if x < 0.0 { "-" } else { "" };
    let Digits { digits, exp } = split_scientific(&format!("{:e}", x.abs()));
    let point = exp + 1;
    if digits.len() as i32 <= point && point <= 21 {
        format!(
            "{sign}{digits}{}",
            "0".repeat(point as usize - digits.len())
        )
    } else if 0 < point && point <= 21 {
        format!("{sign}{}", with_point(&digits, point as usize))
    } else if -6 < point && point <= 0 {
        format!("{sign}0.{}{digits}", "0".repeat(-point as usize))
    } else {
        exponent_form(sign, &digits, exp)
    }
}

/// `x.toFixed(places)`, for `places` up to 100.
pub fn to_fixed(x: f64, places: usize) -> String {
    if !x.is_finite() || x.abs() >= 1e21 {
        return to_string(x);
    }
    let sign = if x < 0.0 { "-" } else { "" };
    let magnitude = x.abs();
    let value = if is_tie(magnitude, places as i32) {
        magnitude.next_up()
    } else {
        magnitude
    };
    format!("{sign}{value:.places$}")
}

/// `x.toPrecision(precision)`, for `precision` from 1 to 100.
pub fn to_precision(x: f64, precision: usize) -> String {
    if let Some(text) = non_finite(x) {
        return text;
    }
    let sign = if x < 0.0 { "-" } else { "" };
    let Digits { digits, exp } = if x == 0.0 {
        Digits {
            digits: "0".repeat(precision),
            exp: 0,
        }
    } else {
        significant(x.abs(), precision)
    };
    if exp < -6 || exp >= precision as i32 {
        exponent_form(sign, &digits, exp)
    } else if exp >= 0 {
        format!("{sign}{}", with_point(&digits, exp as usize + 1))
    } else {
        format!("{sign}0.{}{digits}", "0".repeat((-exp - 1) as usize))
    }
}

/// `x.toExponential(places)`, for `places` up to 100.
pub fn to_exponential(x: f64, places: usize) -> String {
    if let Some(text) = non_finite(x) {
        return text;
    }
    if x == 0.0 {
        return exponent_form("", &"0".repeat(places + 1), 0);
    }
    let sign = if x < 0.0 { "-" } else { "" };
    let Digits { digits, exp } = significant(x.abs(), places + 1);
    exponent_form(sign, &digits, exp)
}

/// `Math.round(x)`: halves go towards positive infinity.
pub fn round(x: f64) -> f64 {
    let floor = x.floor();
    if x - floor >= 0.5 { floor + 1.0 } else { floor }
}

/// `x | 0`.
pub fn to_int32(x: f64) -> i32 {
    if !x.is_finite() {
        return 0;
    }
    if x.abs() < 2_147_483_648.0 {
        return x as i32;
    }
    x.trunc().rem_euclid(4_294_967_296.0) as u32 as i32
}

#[cfg(test)]
mod tests {
    use super::*;

    // Expected values are what Node.js prints for the same expression.
    #[test]
    fn strings_switch_to_exponents_where_javascript_does() {
        for (x, text) in [
            (-0.0, "0"),
            (0.1, "0.1"),
            (1e21, "1e+21"),
            (123456789012345680000.0, "123456789012345680000"),
            (1e-6, "0.000001"),
            (1.5e-7, "1.5e-7"),
            (-1234.5678, "-1234.5678"),
            (f64::NAN, "NaN"),
        ] {
            assert_eq!(to_string(x), text);
        }
    }

    #[test]
    fn exact_ties_round_away_from_zero() {
        assert_eq!(to_fixed(2.5, 0), "3");
        assert_eq!(to_fixed(-2.5, 0), "-3");
        assert_eq!(to_fixed(1.005, 2), "1.00");
        assert_eq!(to_fixed(0.125, 2), "0.13");
        assert_eq!(to_fixed(-0.0001, 2), "-0.00");
        assert_eq!(to_precision(25.0, 1), "3e+1");
        assert_eq!(to_precision(1245.0, 3), "1.25e+3");
        assert_eq!(to_precision(0.000001, 2), "0.0000010");
        assert_eq!(to_exponential(12345.0, 3), "1.235e+4");
        assert_eq!(to_exponential(0.0, 2), "0.00e+0");
    }

    #[test]
    fn rounding_and_int32_match_javascript() {
        assert_eq!(round(-2.5), -2.0);
        assert_eq!(round(2.5), 3.0);
        assert_eq!(round(0.49999999999999994), 0.0);
        assert_eq!(to_int32(4294967297.0), 1);
        assert_eq!(to_int32(2147483648.0), -2147483648);
        assert_eq!(to_int32(-3.7), -3);
    }
}
