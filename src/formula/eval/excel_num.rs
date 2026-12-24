//! Excel's treatment of floating-point numbers: 15 significant digits are
//! what a cell shows, compares and rounds.

/// `x` rounded to 15 significant digits.
pub(super) fn sig15(x: f64) -> f64 {
    if x == 0.0 || !x.is_finite() {
        return x;
    }
    format!("{x:.14e}").parse().unwrap_or(x)
}

/// Equality as Excel sees it: the two numbers agree to 15 significant digits.
pub(super) fn num_eq(a: f64, b: f64) -> bool {
    if a == b {
        return true;
    }
    if (a - b).abs() > a.abs().max(b.abs()) * 1e-14 {
        return false;
    }
    sig15(a) == sig15(b)
}

pub(super) fn num_cmp(a: f64, b: f64) -> std::cmp::Ordering {
    if num_eq(a, b) {
        std::cmp::Ordering::Equal
    } else {
        a.partial_cmp(&b).unwrap_or(std::cmp::Ordering::Equal)
    }
}

/// The result of adding `a` and `b` (`r`), with the cancellation noise of
/// `=0.1+0.2-0.3` removed as Excel does.
pub(super) fn snap_sum(r: f64, a: f64, b: f64) -> f64 {
    if r.abs() <= a.abs().max(b.abs()) * (4.0 * f64::EPSILON) {
        0.0
    } else {
        r
    }
}

/// A number as Excel turns it into text (`=1/3&""`): at most 15 significant
/// digits, and scientific notation once it would need more than 20 characters.
pub(super) fn number_to_text(f: f64) -> String {
    if f == 0.0 {
        return "0".into();
    }
    if !f.is_finite() {
        return f.to_string();
    }
    let formatted = format!("{:.14e}", f.abs());
    let (mantissa, exp) = formatted.split_once('e').unwrap_or((&formatted, "0"));
    let exp: i32 = exp.parse().unwrap_or(0);
    let digits: String = mantissa.chars().filter(|&c| c != '.').collect();
    let digits = digits.trim_end_matches('0');
    let len = digits.len() as i32;
    let plain = if exp < 0 {
        format!("0.{}{digits}", "0".repeat((-exp - 1) as usize))
    } else if exp >= len - 1 {
        format!("{digits}{}", "0".repeat((exp - len + 1) as usize))
    } else {
        let split = (exp + 1) as usize;
        format!("{}.{}", &digits[..split], &digits[split..])
    };
    let body = if plain.len() > 20 {
        let fraction = if digits.len() > 1 {
            format!(".{}", &digits[1..])
        } else {
            String::new()
        };
        let sign = if exp < 0 { '-' } else { '+' };
        format!("{}{fraction}E{sign}{:02}", &digits[..1], exp.abs())
    } else {
        plain
    };
    if f < 0.0 { format!("-{body}") } else { body }
}
