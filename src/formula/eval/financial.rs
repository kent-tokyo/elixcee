//! Financial functions.

use super::*;

// ── PMT ──────────────────────────────────────────────────────────────────────

pub(super) fn func_pmt(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 3 || args.len() > 5 {
        return Err("PMT requires 3 to 5 arguments".into());
    }
    let rate = to_float(&evaluate(&args[0], cells)?)?;
    let nper = to_float(&evaluate(&args[1], cells)?)?;
    let pv = to_float(&evaluate(&args[2], cells)?)?;
    let fv = if args.len() >= 4 {
        to_float(&evaluate(&args[3], cells)?)?
    } else {
        0.0
    };
    let typ = if args.len() >= 5 {
        to_float(&evaluate(&args[4], cells)?)?
    } else {
        0.0
    };
    if nper == 0.0 {
        return Err("PMT: nper cannot be 0".into());
    }
    let result = if rate == 0.0 {
        -(pv + fv) / nper
    } else {
        let factor = compound(rate, nper);
        -(rate * (pv * factor + fv)) / ((factor - 1.0) * (1.0 + rate * typ))
    };
    Ok(Variant::Float(result))
}

// ── Financial functions (FV / PV / NPER / RATE / IPMT / PPMT / NPV / IRR / MIRR / XNPV / XIRR) ──

/// `(1+rate)^nper` as Excel computes it: by repeated squaring for a whole
/// number of periods. `powf` is more accurate, but differs from Excel once
/// `rate` is tiny, where the last digits of the factor decide the result.
pub(super) fn compound(rate: f64, nper: f64) -> f64 {
    let base = 1.0 + rate;
    if nper.fract() != 0.0 || nper.abs() > f64::from(i32::MAX) {
        return base.powf(nper);
    }
    let (mut factor, mut square, mut left) = (1.0, base, nper.abs() as u32);
    while left != 0 {
        if left & 1 == 1 {
            factor *= square;
        }
        square *= square;
        left >>= 1;
    }
    if nper < 0.0 { 1.0 / factor } else { factor }
}

/// Future value: FV(rate, nper, pmt, [pv=0], [type=0])
pub(super) fn annuity_fv(rate: f64, nper: f64, pmt: f64, pv: f64, typ: f64) -> f64 {
    if rate == 0.0 {
        -(pv + pmt * nper)
    } else {
        let factor = compound(rate, nper);
        -(pv * factor + pmt * (1.0 + rate * typ) * (factor - 1.0) / rate)
    }
}

/// PMT helper (same logic as func_pmt, usable internally)
pub(super) fn compute_pmt(rate: f64, nper: f64, pv: f64, fv: f64, typ: f64) -> f64 {
    if nper == 0.0 {
        return f64::NAN;
    }
    if rate == 0.0 {
        -(pv + fv) / nper
    } else {
        let factor = compound(rate, nper);
        -(rate * (pv * factor + fv)) / ((factor - 1.0) * (1.0 + rate * typ))
    }
}

pub(super) fn func_fv(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 3 || args.len() > 5 {
        return Err("FV requires 3 to 5 arguments".into());
    }
    let rate = to_float(&evaluate(&args[0], cells)?)?;
    let nper = to_float(&evaluate(&args[1], cells)?)?;
    let pmt = to_float(&evaluate(&args[2], cells)?)?;
    let pv = if args.len() >= 4 {
        to_float(&evaluate(&args[3], cells)?)?
    } else {
        0.0
    };
    let typ = if args.len() >= 5 {
        to_float(&evaluate(&args[4], cells)?)?
    } else {
        0.0
    };
    Ok(Variant::Float(annuity_fv(rate, nper, pmt, pv, typ)))
}

pub(super) fn func_pv(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 3 || args.len() > 5 {
        return Err("PV requires 3 to 5 arguments".into());
    }
    let rate = to_float(&evaluate(&args[0], cells)?)?;
    let nper = to_float(&evaluate(&args[1], cells)?)?;
    let pmt = to_float(&evaluate(&args[2], cells)?)?;
    let fv = if args.len() >= 4 {
        to_float(&evaluate(&args[3], cells)?)?
    } else {
        0.0
    };
    let typ = if args.len() >= 5 {
        to_float(&evaluate(&args[4], cells)?)?
    } else {
        0.0
    };
    let result = if rate == 0.0 {
        -(fv + pmt * nper)
    } else {
        let factor = compound(rate, nper);
        -(fv / factor + pmt * (1.0 + rate * typ) * (1.0 - 1.0 / factor) / rate)
    };
    Ok(Variant::Float(result))
}

pub(super) fn func_nper(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 3 || args.len() > 5 {
        return Err("NPER requires 3 to 5 arguments".into());
    }
    let rate = to_float(&evaluate(&args[0], cells)?)?;
    let pmt = to_float(&evaluate(&args[1], cells)?)?;
    let pv = to_float(&evaluate(&args[2], cells)?)?;
    let fv = if args.len() >= 4 {
        to_float(&evaluate(&args[3], cells)?)?
    } else {
        0.0
    };
    let typ = if args.len() >= 5 {
        to_float(&evaluate(&args[4], cells)?)?
    } else {
        0.0
    };
    let result = if rate == 0.0 {
        if pmt == 0.0 {
            return Ok(Variant::Error(ExcelError::DivZero));
        }
        -(pv + fv) / pmt
    } else {
        let z = pmt * (1.0 + rate * typ) / rate;
        let numer = z - fv;
        let denom = z + pv;
        if denom == 0.0 || numer / denom <= 0.0 {
            return Ok(Variant::Error(ExcelError::Num));
        }
        (numer / denom).ln() / (1.0 + rate).ln()
    };
    Ok(Variant::Float(result))
}

pub(super) fn func_rate(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 3 || args.len() > 6 {
        return Err("RATE requires 3 to 6 arguments".into());
    }
    let nper = to_float(&evaluate(&args[0], cells)?)?;
    let pmt = to_float(&evaluate(&args[1], cells)?)?;
    let pv = to_float(&evaluate(&args[2], cells)?)?;
    let fv = if args.len() >= 4 {
        to_float(&evaluate(&args[3], cells)?)?
    } else {
        0.0
    };
    let typ = if args.len() >= 5 {
        to_float(&evaluate(&args[4], cells)?)?
    } else {
        0.0
    };
    let guess = if args.len() >= 6 {
        to_float(&evaluate(&args[5], cells)?)?
    } else {
        0.1
    };
    // Newton-Raphson
    let mut r = guess;
    for _ in 0..100 {
        let a = (1.0 + r).powf(nper);
        let da = nper * (1.0 + r).powf(nper - 1.0);
        let f = pv * a + pmt * (1.0 + r * typ) * (a - 1.0) / r + fv;
        let df = pv * da
            + pmt * (typ * (a - 1.0) / r + (1.0 + r * typ) * (da * r - (a - 1.0)) / (r * r));
        let delta = f / df;
        r -= delta;
        if delta.abs() < 1e-10 {
            // A rate of -100% or less per period is no rate.
            if r <= -1.0 {
                break;
            }
            return Ok(Variant::Float(r));
        }
    }
    Ok(Variant::Error(ExcelError::Num)) // did not converge
}

pub(super) fn func_ispmt(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 4 {
        return Err("ISPMT requires 4 arguments".into());
    }
    let rate = to_float(&evaluate(&args[0], cells)?)?;
    let per = to_float(&evaluate(&args[1], cells)?)?;
    let nper = to_float(&evaluate(&args[2], cells)?)?;
    let pv = to_float(&evaluate(&args[3], cells)?)?;
    if !rate.is_finite()
        || !per.is_finite()
        || !nper.is_finite()
        || !pv.is_finite()
        || per.fract() != 0.0
        || nper.fract() != 0.0
        || nper <= 0.0
        || per < 1.0
        || per > nper
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(pv * rate * (per / nper - 1.0)))
}

/// The level payment of an IPMT/PPMT call and the interest part of it in
/// period `per`. The inner `Err` is a worksheet error value.
fn payment_parts(
    name: &str,
    args: &[FormulaExpr],
    cells: &CellMap,
) -> Result<Result<(f64, f64), ExcelError>, String> {
    if args.len() < 4 || args.len() > 6 {
        return Err(format!("{name} requires 4 to 6 arguments"));
    }
    let rate = to_float(&evaluate(&args[0], cells)?)?;
    let per_f = to_float(&evaluate(&args[1], cells)?)?;
    if per_f.fract() != 0.0 {
        return Ok(Err(ExcelError::Value));
    }
    let per = per_f as i64;
    let nper = to_float(&evaluate(&args[2], cells)?)?;
    let pv = to_float(&evaluate(&args[3], cells)?)?;
    let fv = if args.len() >= 5 {
        to_float(&evaluate(&args[4], cells)?)?
    } else {
        0.0
    };
    let typ = if args.len() >= 6 {
        to_float(&evaluate(&args[5], cells)?)?
    } else {
        0.0
    };
    if per < 1 || per as f64 > nper {
        return Ok(Err(ExcelError::Num));
    }
    let payment = compute_pmt(rate, nper, pv, fv, typ);
    // Remaining balance after (per-1) periods = annuity_fv(rate, per-1, pmt, pv, typ)
    let balance = annuity_fv(rate, (per - 1) as f64, payment, pv, typ);
    let mut interest = balance * rate;
    if typ == 1.0 {
        if per == 1 {
            return Ok(Ok((payment, 0.0)));
        }
        interest /= 1.0 + rate;
    }
    Ok(Ok((payment, interest)))
}

pub(super) fn func_ipmt(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    Ok(match payment_parts("IPMT", args, cells)? {
        Ok((_, interest)) => Variant::Float(interest),
        Err(error) => Variant::Error(error),
    })
}

pub(super) fn func_ppmt(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    Ok(match payment_parts("PPMT", args, cells)? {
        Ok((payment, interest)) => Variant::Float(payment - interest),
        Err(error) => Variant::Error(error),
    })
}

/// Most periods a depreciation or cumulative-payment loop walks.
const MAX_PERIODS: i64 = 1_000_000;

pub(super) fn cumulative_interest_or_principal(
    args: &[FormulaExpr],
    cells: &CellMap,
    principal: bool,
) -> Result<Variant, String> {
    let name = if principal { "CUMPRINC" } else { "CUMIPMT" };
    if args.len() != 6 {
        return Err(format!("{name} requires 6 arguments"));
    }
    let rate = to_float(&evaluate(&args[0], cells)?)?;
    let nper = to_float(&evaluate(&args[1], cells)?)?;
    let pv = to_float(&evaluate(&args[2], cells)?)?;
    let start = to_float(&evaluate(&args[3], cells)?)?;
    let end = to_float(&evaluate(&args[4], cells)?)?;
    let typ = to_float(&evaluate(&args[5], cells)?)?;
    if ![rate, nper, pv, start, end, typ]
        .into_iter()
        .all(f64::is_finite)
        || rate <= 0.0
        || nper < 1.0
        || pv <= 0.0
        || start < 1.0
        || end < start
        || end > nper
        || (typ != 0.0 && typ != 1.0)
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let start = start.ceil() as i64;
    let end = end.floor() as i64;
    if end - start > MAX_PERIODS {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let mut total = 0.0;
    let pmt = compute_pmt(rate, nper, pv, 0.0, typ);
    for period in start..=end {
        // Include the start-of-period payment convention in the balance
        // before extracting interest, as for IPMT.
        let balance = annuity_fv(rate, (period - 1) as f64, pmt, pv, typ);
        let mut interest = balance * rate;
        if typ == 1.0 {
            if period == 1 {
                interest = 0.0;
            } else {
                interest /= 1.0 + rate;
            }
        }
        total += if principal { pmt - interest } else { interest };
    }
    if !total.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(total))
}

pub(super) fn func_cumipmt(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    cumulative_interest_or_principal(args, cells, false)
}

pub(super) fn func_cumprinc(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    cumulative_interest_or_principal(args, cells, true)
}

pub(super) fn func_fvschedule(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("FVSCHEDULE requires 2 arguments".into());
    }
    let principal = to_float(&evaluate(&args[0], cells)?)?;
    let rates = collect_nums(&args[1..], cells)?;
    if !principal.is_finite() || rates.iter().any(|rate| !rate.is_finite() || *rate <= -1.0) {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let result = rates
        .iter()
        .fold(principal, |value, rate| value * (1.0 + rate));
    if !result.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(result))
}

pub(super) fn func_dollarde(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("DOLLARDE requires 2 arguments".into());
    }
    let dollar = to_float(&evaluate(&args[0], cells)?)?;
    let fraction = to_float(&evaluate(&args[1], cells)?)?;
    if !dollar.is_finite() || !fraction.is_finite() || fraction < 1.0 || fraction.fract() != 0.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    // The digits after the point count in tenths, hundredths, ... as wide as
    // the fraction is.
    let scale = 10_f64.powf(fraction.log10().ceil());
    let sign = dollar.signum();
    let magnitude = dollar.abs();
    let whole = magnitude.trunc();
    let result = sign * (whole + (magnitude - whole) * scale / fraction);
    Ok(Variant::Float(result))
}

pub(super) fn func_dollarfr(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("DOLLARFR requires 2 arguments".into());
    }
    let dollar = to_float(&evaluate(&args[0], cells)?)?;
    let fraction = to_float(&evaluate(&args[1], cells)?)?;
    if !dollar.is_finite() || !fraction.is_finite() || fraction < 1.0 || fraction.fract() != 0.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    // The digits after the point count in tenths, hundredths, ... as wide as
    // the fraction is.
    let scale = 10_f64.powf(fraction.log10().ceil());
    let sign = dollar.signum();
    let magnitude = dollar.abs();
    let whole = magnitude.trunc();
    let result = sign * (whole + (magnitude - whole) * fraction / scale);
    Ok(Variant::Float(result))
}

pub(super) fn euro_currency(code: &str) -> Option<(f64, u32)> {
    // Fixed EU conversion rates: units of the legacy currency per EUR and
    // the currency-specific calculation/display precision used by Excel.
    Some(match code.to_ascii_uppercase().as_str() {
        "BEF" => (40.3399, 0),
        "LUF" => (40.3399, 0),
        "DEM" => (1.95583, 2),
        "ESP" => (166.386, 0),
        "FRF" => (6.55957, 2),
        "IEP" => (0.787564, 2),
        "ITL" => (1936.27, 0),
        "NLG" => (2.20371, 2),
        "ATS" => (13.7603, 2),
        "PTE" => (200.482, 0),
        "FIM" => (5.94573, 2),
        "GRD" => (340.750, 0),
        "SIT" => (239.640, 2),
        "EUR" => (1.0, 2),
        _ => return None,
    })
}

pub(super) fn round_significant(value: f64, digits: i32) -> f64 {
    if value == 0.0 {
        return value;
    }
    let scale = 10f64.powi(digits - 1 - value.abs().log10().floor() as i32);
    (value * scale).round() / scale
}

pub(super) fn func_euroconvert(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 3 || args.len() > 5 {
        return Err("EUROCONVERT requires 3 to 5 arguments".into());
    }
    let number = to_float(&evaluate(&args[0], cells)?)?;
    let source = to_str(&evaluate(&args[1], cells)?).to_ascii_uppercase();
    let target = to_str(&evaluate(&args[2], cells)?).to_ascii_uppercase();
    let full_precision = if args.len() >= 4 {
        to_float(&evaluate(&args[3], cells)?)? != 0.0
    } else {
        false
    };
    let triangulation_precision = if args.len() == 5 {
        let value = to_float(&evaluate(&args[4], cells)?)?;
        if !value.is_finite() || value.fract() != 0.0 || value < 3.0 {
            return Ok(Variant::Error(ExcelError::Value));
        }
        Some(value as i32)
    } else {
        None
    };
    let Some((source_rate, _)) = euro_currency(&source) else {
        return Ok(Variant::Error(ExcelError::Value));
    };
    let Some((target_rate, target_precision)) = euro_currency(&target) else {
        return Ok(Variant::Error(ExcelError::Value));
    };
    if !number.is_finite() {
        return Ok(Variant::Error(ExcelError::Value));
    }
    if source == target {
        return Ok(as_integer_if_whole(number));
    }
    let mut euros = number / source_rate;
    if source != "EUR"
        && target != "EUR"
        && let Some(precision) = triangulation_precision
    {
        euros = round_significant(euros, precision);
    }
    let mut result = euros * target_rate;
    if !full_precision {
        // the currency's precision is decimal places (2 for EUR, 0 for BEF)
        let scale = 10f64.powi(target_precision as i32);
        result = (result * scale).round() / scale;
    }
    if !result.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(as_integer_if_whole(result))
}

pub(super) fn bond_day_fraction(
    settlement: f64,
    maturity: f64,
    basis: f64,
) -> Result<f64, Variant> {
    if !settlement.is_finite()
        || !maturity.is_finite()
        || !basis.is_finite()
        || maturity <= settlement
        || basis.fract() != 0.0
        || !(0.0..=4.0).contains(&basis)
    {
        return Err(Variant::Error(ExcelError::Num));
    }
    let fraction = year_fraction(
        settlement.trunc() as i64,
        maturity.trunc() as i64,
        basis as i32,
    );
    if fraction <= 0.0 {
        return Err(Variant::Error(ExcelError::Num));
    }
    Ok(fraction)
}

/// `bond_day_fraction` for a security paying at maturity: on basis 1 every
/// span is measured in the year of `issue`..`settlement`.
fn maturity_fraction(
    from: f64,
    to: f64,
    issue: f64,
    settlement: f64,
    basis: f64,
) -> Result<f64, Variant> {
    let fraction = bond_day_fraction(from, to, basis)?;
    if basis != 1.0 || issue >= settlement {
        return Ok(fraction);
    }
    let held = bond_day_fraction(issue, settlement, basis)?;
    let year = (settlement.trunc() - issue.trunc()) / held;
    Ok((to.trunc() - from.trunc()) / year)
}

pub(super) fn coupon_month_shift(serial: i64, months: i32) -> i64 {
    let (year, month, day) = serial_to_ymd(serial);
    let total = year * 12 + month as i32 - 1 + months;
    let shifted_year = total.div_euclid(12);
    let shifted_month = (total.rem_euclid(12) + 1) as u32;
    let last = days_in_month(shifted_year, shifted_month);
    let shifted_day = if day == days_in_month(year, month) {
        last
    } else {
        day.min(last)
    };
    date_to_serial(shifted_year, shifted_month, shifted_day)
}

pub(super) fn coupon_arguments(
    args: &[FormulaExpr],
    cells: &CellMap,
    name: &str,
) -> Result<(i64, i64, i32, i32), String> {
    if args.len() < 3 || args.len() > 4 {
        return Err(format!("{name} requires 3 or 4 arguments"));
    }
    let settlement = to_float(&evaluate(&args[0], cells)?)?;
    let maturity = to_float(&evaluate(&args[1], cells)?)?;
    let frequency = to_float(&evaluate(&args[2], cells)?)?;
    let basis = if args.len() == 4 {
        to_float(&evaluate(&args[3], cells)?)?
    } else {
        0.0
    };
    if !settlement.is_finite()
        || !maturity.is_finite()
        || !frequency.is_finite()
        || !basis.is_finite()
        || settlement.fract() != 0.0
        || maturity.fract() != 0.0
        || frequency.fract() != 0.0
        || basis.fract() != 0.0
        || maturity <= settlement
        || !matches!(frequency as i32, 1 | 2 | 4)
        || !(0.0..=4.0).contains(&basis)
    {
        return Err(format!(
            "{name}: invalid settlement, maturity, frequency, or basis"
        ));
    }
    Ok((
        settlement as i64,
        maturity as i64,
        frequency as i32,
        basis as i32,
    ))
}

/// The coupon dates around `settlement`, or `None` when the schedule would
/// have to start before 1900-01-01 (the serial calendar's first day).
pub(super) fn coupon_boundaries(
    settlement: i64,
    maturity: i64,
    frequency: i32,
) -> Option<(i64, i64)> {
    let months = 12 / frequency;
    let mut next = maturity;
    for period in 1.. {
        // Counted from maturity so that a short month doesn't move the day.
        let previous = coupon_month_shift(maturity, -months * period);
        if previous >= next {
            return None;
        }
        if previous <= settlement {
            return Some((previous, next));
        }
        next = previous;
    }
    None
}

/// Days in a coupon period: 30/360 and actual/365 bases use a nominal year.
pub(super) fn coupon_period_days(start: i64, end: i64, frequency: i32, basis: i32) -> f64 {
    match basis {
        1 => (end - start) as f64,
        3 => 365.0 / f64::from(frequency),
        _ => 360.0 / f64::from(frequency),
    }
}

/// Days from the previous coupon to settlement. The 30/360 US rule used for
/// coupons turns the end of February into the 30th, but a 31st after it
/// stays the 31st.
pub(super) fn coupon_accrued_days(previous: i64, settlement: i64, basis: i32) -> f64 {
    if basis != 0 {
        return coupon_day_count(previous, settlement, basis);
    }
    let (y1, m1, d1) = serial_to_ymd(previous);
    let (y2, m2, d2) = serial_to_ymd(settlement);
    let february_end = |y, m, d| m == 2 && d == days_in_month(y, m);
    let mut a = d1;
    let mut b = d2;
    if february_end(y1, m1, d1) && february_end(y2, m2, d2) {
        b = 30;
    }
    if b == 31 && d1 >= 30 {
        b = 30;
    }
    if d1 == 31 || february_end(y1, m1, d1) {
        a = 30;
    }
    let months = (y2 - y1) * 12 + m2 as i32 - m1 as i32;
    f64::from(months * 30 + b as i32 - a as i32)
}

/// Days from settlement to the next coupon.
pub(super) fn coupon_days_left(previous: i64, settlement: i64, next: i64, basis: i32) -> f64 {
    if basis == 0 {
        360.0 / coupons_per_year(previous, next) - coupon_accrued_days(previous, settlement, basis)
    } else {
        coupon_day_count(settlement, next, basis)
    }
}

fn coupons_per_year(previous: i64, next: i64) -> f64 {
    (365.0 / (next - previous) as f64).round()
}

/// True when February 29 falls after `start` and no later than `end`.
fn covers_leap_day(start: i64, end: i64) -> bool {
    (serial_to_ymd(start).0..=serial_to_ymd(end).0).any(|year| {
        is_leap(year) && {
            let leap_day = date_to_serial(year, 2, 29);
            leap_day > start && leap_day <= end
        }
    })
}

/// YEARFRAC, in either order of the dates.
pub(super) fn year_fraction(first: i64, second: i64, basis: i32) -> f64 {
    let (start, end) = (first.min(second), first.max(second));
    let (y1, m1, d1) = serial_to_ymd(start);
    let (y2, m2, d2) = serial_to_ymd(end);
    let days = (end - start) as f64;
    match basis {
        0 => {
            let february_end = |y, m, d| m == 2 && d == days_in_month(y, m);
            let (mut a, mut b) = (d1, d2);
            if february_end(y1, m1, d1) && february_end(y2, m2, d2) {
                b = 30;
            }
            if a == 31 || february_end(y1, m1, d1) {
                a = 30;
            }
            // The end moves back only when the start was a 30th or 31st
            // itself, not one made so by ending February.
            if b == 31 && d1 >= 30 {
                b = 30;
            }
            let months = (y2 - y1) * 12 + m2 as i32 - m1 as i32;
            f64::from(months * 30 + b as i32 - a as i32) / 360.0
        }
        4 => days360_serial(start, end, true) as f64 / 360.0,
        2 => days / 360.0,
        3 => days / 365.0,
        _ => {
            let within_a_year = y1 == y2 || (y2 == y1 + 1 && (m2, d2) <= (m1, d1));
            let year = if !within_a_year {
                (y1..=y2)
                    .map(|y| if is_leap(y) { 366.0 } else { 365.0 })
                    .sum::<f64>()
                    / f64::from(y2 - y1 + 1)
            } else if (y1 == y2 && is_leap(y1)) || covers_leap_day(start - 1, end) {
                366.0
            } else {
                365.0
            };
            days / year
        }
    }
}

pub(super) fn coupon_day_count(start: i64, end: i64, basis: i32) -> f64 {
    if basis == 0 || basis == 4 {
        days360_serial(start, end, basis == 4) as f64
    } else {
        (end - start) as f64
    }
}

pub(super) fn func_accrint(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 6 || args.len() > 8 {
        return Err("ACCRINT requires 6 to 8 arguments".into());
    }
    let issue = to_float(&evaluate(&args[0], cells)?)?;
    let first_interest = to_float(&evaluate(&args[1], cells)?)?;
    let settlement = to_float(&evaluate(&args[2], cells)?)?;
    let rate = to_float(&evaluate(&args[3], cells)?)?;
    let par = to_float(&evaluate(&args[4], cells)?)?;
    let frequency = to_float(&evaluate(&args[5], cells)?)?;
    let basis = if args.len() >= 7 {
        to_float(&evaluate(&args[6], cells)?)?
    } else {
        0.0
    };
    let calc_method = if args.len() == 8 {
        to_float(&evaluate(&args[7], cells)?)?
    } else {
        1.0
    };
    if !issue.is_finite()
        || !first_interest.is_finite()
        || !settlement.is_finite()
        || !rate.is_finite()
        || !par.is_finite()
        || !frequency.is_finite()
        || !basis.is_finite()
        || !calc_method.is_finite()
        || issue.fract() != 0.0
        || first_interest.fract() != 0.0
        || settlement.fract() != 0.0
        || first_interest <= issue
        || settlement <= issue
        || rate < 0.0
        || par <= 0.0
        || frequency.fract() != 0.0
        || !matches!(frequency as i32, 1 | 2 | 4)
        || basis.fract() != 0.0
        || !(0.0..=4.0).contains(&basis)
        || (calc_method != 0.0 && calc_method != 1.0)
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let issue = issue as i64;
    let first_interest = first_interest as i64;
    let settlement = settlement as i64;
    let frequency = frequency as i32;
    let basis = basis as i32;
    let months = 12 / frequency;
    let mut next_coupon = first_interest;
    while next_coupon <= settlement {
        next_coupon = coupon_month_shift(next_coupon, months);
    }
    // Interest runs from the issue date, over every coupon period up to
    // settlement: a whole period counts 1, a part of one by its days.
    let first_start = coupon_month_shift(first_interest, -months);
    let normal = coupon_period_days(first_start, first_interest, frequency, basis);
    let mut periods = 0.0;
    let mut end = next_coupon;
    loop {
        let start = coupon_month_shift(end, -months);
        if start >= end || normal <= 0.0 {
            return Ok(Variant::Error(ExcelError::Num));
        }
        periods += if issue <= start && settlement >= end {
            1.0
        } else {
            coupon_day_count(issue.max(start), settlement.min(end), basis).max(0.0) / normal
        };
        if start <= issue {
            break;
        }
        end = start;
    }
    Ok(Variant::Float(par * rate / frequency as f64 * periods))
}

pub(super) fn func_accrintm(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 3 || args.len() > 5 {
        return Err("ACCRINTM requires 3 to 5 arguments".into());
    }
    let issue = to_float(&evaluate(&args[0], cells)?)?;
    let maturity = to_float(&evaluate(&args[1], cells)?)?;
    let rate = to_float(&evaluate(&args[2], cells)?)?;
    let par = if args.len() >= 4 {
        to_float(&evaluate(&args[3], cells)?)?
    } else {
        1000.0
    };
    let basis = if args.len() == 5 {
        to_float(&evaluate(&args[4], cells)?)?
    } else {
        0.0
    };
    let year_fraction = match bond_day_fraction(issue, maturity, basis) {
        Ok(value) => value,
        Err(error) => return Ok(error),
    };
    if !rate.is_finite() || !par.is_finite() || !basis.is_finite() || rate < 0.0 || par <= 0.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(par * rate * year_fraction))
}

pub(super) fn func_coupdaybs(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let (settlement, maturity, frequency, basis) = coupon_arguments(args, cells, "COUPDAYBS")?;
    let Some((previous, _)) = coupon_boundaries(settlement, maturity, frequency) else {
        return Ok(Variant::Error(ExcelError::Num));
    };
    Ok(Variant::Float(coupon_accrued_days(
        previous, settlement, basis,
    )))
}

pub(super) fn func_coupdays(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let (settlement, maturity, frequency, basis) = coupon_arguments(args, cells, "COUPDAYS")?;
    let Some((previous, next)) = coupon_boundaries(settlement, maturity, frequency) else {
        return Ok(Variant::Error(ExcelError::Num));
    };
    Ok(Variant::Float(coupon_period_days(
        previous, next, frequency, basis,
    )))
}

pub(super) fn func_coupdaysnc(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let (settlement, maturity, frequency, basis) = coupon_arguments(args, cells, "COUPDAYSNC")?;
    let Some((previous, next)) = coupon_boundaries(settlement, maturity, frequency) else {
        return Ok(Variant::Error(ExcelError::Num));
    };
    Ok(Variant::Float(coupon_days_left(
        previous, settlement, next, basis,
    )))
}

pub(super) fn func_coupncd(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let (settlement, maturity, frequency, _) = coupon_arguments(args, cells, "COUPNCD")?;
    let Some((_, next)) = coupon_boundaries(settlement, maturity, frequency) else {
        return Ok(Variant::Error(ExcelError::Num));
    };
    Ok(Variant::Date(next))
}

pub(super) fn func_coupnum(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let (settlement, maturity, frequency, _) = coupon_arguments(args, cells, "COUPNUM")?;
    let months = 12 / frequency;
    let Some((_, mut next)) = coupon_boundaries(settlement, maturity, frequency) else {
        return Ok(Variant::Error(ExcelError::Num));
    };
    let mut count = 0_i64;
    while next <= maturity {
        count += 1;
        next = coupon_month_shift(next, months);
        if count > 10_000 {
            return Ok(Variant::Error(ExcelError::Num));
        }
    }
    Ok(Variant::Integer(count))
}

pub(super) fn func_couppcd(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let (settlement, maturity, frequency, _) = coupon_arguments(args, cells, "COUPPCD")?;
    let Some((previous, _)) = coupon_boundaries(settlement, maturity, frequency) else {
        return Ok(Variant::Error(ExcelError::Num));
    };
    Ok(Variant::Date(previous))
}

pub(super) fn maturity_security_arguments(
    args: &[FormulaExpr],
    cells: &CellMap,
    name: &str,
) -> Result<(f64, f64, f64, f64, i32), String> {
    if args.len() < 4 || args.len() > 5 {
        return Err(format!("{name} requires 4 or 5 arguments"));
    }
    let settlement = to_float(&evaluate(&args[0], cells)?)?;
    let maturity = to_float(&evaluate(&args[1], cells)?)?;
    let investment = to_float(&evaluate(&args[2], cells)?)?;
    let redemption = to_float(&evaluate(&args[3], cells)?)?;
    let basis = if args.len() == 5 {
        to_float(&evaluate(&args[4], cells)?)?
    } else {
        0.0
    };
    if !settlement.is_finite()
        || !maturity.is_finite()
        || !investment.is_finite()
        || !redemption.is_finite()
        || !basis.is_finite()
        || settlement.fract() != 0.0
        || maturity.fract() != 0.0
        || maturity <= settlement
        || investment <= 0.0
        || redemption <= 0.0
        || basis.fract() != 0.0
        || !(0.0..=4.0).contains(&basis)
    {
        return Err(format!("{name}: invalid security arguments"));
    }
    Ok((settlement, maturity, investment, redemption, basis as i32))
}

pub(super) fn func_intrate(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let (settlement, maturity, investment, redemption, basis) =
        maturity_security_arguments(args, cells, "INTRATE")?;
    let year_fraction = match bond_day_fraction(settlement, maturity, basis as f64) {
        Ok(value) => value,
        Err(error) => return Ok(error),
    };
    Ok(Variant::Float(
        (redemption / investment - 1.0) / year_fraction,
    ))
}

pub(super) fn func_pricemat(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 5 || args.len() > 6 {
        return Err("PRICEMAT requires 5 or 6 arguments".into());
    }
    let settlement = to_float(&evaluate(&args[0], cells)?)?;
    let maturity = to_float(&evaluate(&args[1], cells)?)?;
    let issue = to_float(&evaluate(&args[2], cells)?)?;
    let rate = to_float(&evaluate(&args[3], cells)?)?;
    let yield_rate = to_float(&evaluate(&args[4], cells)?)?;
    let basis = if args.len() == 6 {
        to_float(&evaluate(&args[5], cells)?)?
    } else {
        0.0
    };
    let issue_fraction = match maturity_fraction(issue, maturity, issue, settlement, basis) {
        Ok(value) => value,
        Err(error) => return Ok(error),
    };
    let settlement_fraction =
        match maturity_fraction(settlement, maturity, issue, settlement, basis) {
            Ok(value) => value,
            Err(error) => return Ok(error),
        };
    // Here `issue_fraction` runs from issue and `settlement_fraction` is what
    // is left after settlement.
    let accrued = match bond_day_fraction(issue, settlement, basis) {
        Ok(value) => value,
        Err(error) => return Ok(error),
    };
    let denominator = 1.0 + yield_rate * settlement_fraction;
    if !rate.is_finite()
        || !yield_rate.is_finite()
        || !basis.is_finite()
        || denominator <= 0.0
        || issue >= settlement
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(
        (100.0 + 100.0 * rate * issue_fraction) / denominator - 100.0 * rate * accrued,
    ))
}

pub(super) fn func_yieldmat(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 5 || args.len() > 6 {
        return Err("YIELDMAT requires 5 or 6 arguments".into());
    }
    let settlement = to_float(&evaluate(&args[0], cells)?)?;
    let maturity = to_float(&evaluate(&args[1], cells)?)?;
    let issue = to_float(&evaluate(&args[2], cells)?)?;
    let rate = to_float(&evaluate(&args[3], cells)?)?;
    let price = to_float(&evaluate(&args[4], cells)?)?;
    let basis = if args.len() == 6 {
        to_float(&evaluate(&args[5], cells)?)?
    } else {
        0.0
    };
    let issue_fraction = match maturity_fraction(issue, maturity, issue, settlement, basis) {
        Ok(value) => value,
        Err(error) => return Ok(error),
    };
    let settlement_fraction =
        match maturity_fraction(settlement, maturity, issue, settlement, basis) {
            Ok(value) => value,
            Err(error) => return Ok(error),
        };
    if !rate.is_finite()
        || !price.is_finite()
        || !basis.is_finite()
        || price <= 0.0
        || issue >= settlement
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let accrued = match bond_day_fraction(issue, settlement, basis) {
        Ok(value) => value,
        Err(error) => return Ok(error),
    };
    let paid = price / 100.0 + rate * accrued;
    Ok(Variant::Float(
        (1.0 + rate * issue_fraction - paid) / paid / settlement_fraction,
    ))
}

pub(super) fn func_duration(
    args: &[FormulaExpr],
    cells: &CellMap,
    modified: bool,
) -> Result<Variant, String> {
    if args.len() < 5 || args.len() > 6 {
        return Err(format!(
            "{} requires 5 or 6 arguments",
            if modified { "MDURATION" } else { "DURATION" }
        ));
    }
    let settlement = to_float(&evaluate(&args[0], cells)?)?;
    let maturity = to_float(&evaluate(&args[1], cells)?)?;
    let coupon_rate = to_float(&evaluate(&args[2], cells)?)?;
    let yield_rate = to_float(&evaluate(&args[3], cells)?)?;
    let frequency = to_float(&evaluate(&args[4], cells)?)?;
    let basis = if args.len() == 6 {
        to_float(&evaluate(&args[5], cells)?)?
    } else {
        0.0
    };
    if !settlement.is_finite()
        || !maturity.is_finite()
        || !coupon_rate.is_finite()
        || !yield_rate.is_finite()
        || !frequency.is_finite()
        || !basis.is_finite()
        || settlement.fract() != 0.0
        || maturity.fract() != 0.0
        || maturity <= settlement
        || frequency.fract() != 0.0
        || !matches!(frequency as i32, 1 | 2 | 4)
        || basis.fract() != 0.0
        || !(0.0..=4.0).contains(&basis)
        || yield_rate <= -frequency
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let frequency = frequency as i32;
    let basis = basis as i32;
    let maturity_serial = maturity as i64;
    let Some((previous, next_coupon)) =
        coupon_boundaries(settlement as i64, maturity_serial, frequency)
    else {
        return Ok(Variant::Error(ExcelError::Num));
    };
    let period_days = coupon_period_days(previous, next_coupon, frequency, basis);
    let first_days = period_days - coupon_accrued_days(previous, settlement as i64, basis);
    if period_days <= 0.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let periods_per_year = frequency as f64;
    let coupon = 100.0 * coupon_rate / periods_per_year;
    let rate_per_period = yield_rate / periods_per_year;
    let mut payment_date = next_coupon;
    let mut period_index = 0_i64;
    let mut price = 0.0;
    let mut weighted = 0.0;
    while payment_date <= maturity_serial {
        period_index += 1;
        let periods_from_settlement = (period_index - 1) as f64 + first_days / period_days;
        let discount = (1.0 + rate_per_period).powf(periods_from_settlement);
        let cashflow = coupon
            + if payment_date == maturity_serial {
                100.0
            } else {
                0.0
            };
        price += cashflow / discount;
        weighted += (periods_from_settlement / periods_per_year) * cashflow / discount;
        payment_date = coupon_month_shift(payment_date, 12 / frequency);
        if period_index > 10_000 {
            return Ok(Variant::Error(ExcelError::Num));
        }
    }
    if !price.is_finite() || price <= 0.0 || !weighted.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let duration = weighted / price;
    let result = if modified {
        duration / (1.0 + rate_per_period)
    } else {
        duration
    };
    Ok(Variant::Float(result))
}

pub(super) fn bond_price_for_yield(
    settlement: i64,
    maturity: i64,
    coupon_rate: f64,
    yield_rate: f64,
    redemption: f64,
    frequency: i32,
    basis: i32,
) -> Result<f64, Variant> {
    if !coupon_rate.is_finite()
        || !yield_rate.is_finite()
        || !redemption.is_finite()
        || redemption <= 0.0
        || yield_rate <= -(frequency as f64)
    {
        return Err(Variant::Error(ExcelError::Num));
    }
    let Some((previous, next_coupon)) = coupon_boundaries(settlement, maturity, frequency) else {
        return Err(Variant::Error(ExcelError::Num));
    };
    let period_days = coupon_period_days(previous, next_coupon, frequency, basis);
    if period_days <= 0.0 {
        return Err(Variant::Error(ExcelError::Num));
    }
    let accrued_days = coupon_accrued_days(previous, settlement, basis);
    let frequency_f = frequency as f64;
    let coupon = redemption * coupon_rate / frequency_f;
    let rate_per_period = yield_rate / frequency_f;
    let mut payment_date = next_coupon;
    let mut period_index = 0_i64;
    let mut dirty_price = 0.0;
    let months = 12 / frequency;
    // Coupons still to be paid, counted back from maturity.
    let mut left = 0;
    while coupon_month_shift(maturity, -months * left) > settlement {
        left += 1;
        if left > 10_000 {
            return Err(Variant::Error(ExcelError::Num));
        }
    }
    if left == 1 {
        // The last period pays simple interest.
        let remaining = coupon_days_left(previous, settlement, next_coupon, basis);
        let price = (redemption + coupon) / (1.0 + remaining / period_days * rate_per_period)
            - coupon * accrued_days / period_days;
        return if price.is_finite() && price > 0.0 {
            Ok(price)
        } else {
            Err(Variant::Error(ExcelError::Num))
        };
    }
    // With more coupons to come, Excel takes the rest of the first period as
    // what the accrued days leave of it.
    let first_days = period_days - accrued_days;
    while payment_date <= maturity {
        period_index += 1;
        let periods_from_settlement = (period_index - 1) as f64 + first_days / period_days;
        let discount = (1.0 + rate_per_period).powf(periods_from_settlement);
        let cashflow = coupon
            + if payment_date == maturity {
                redemption
            } else {
                0.0
            };
        dirty_price += cashflow / discount;
        if payment_date == maturity {
            break;
        }
        payment_date = coupon_month_shift(maturity, -months * (left - 1 - period_index as i32));
    }
    let accrued = coupon * accrued_days / period_days;
    let clean_price = dirty_price - accrued;
    if !clean_price.is_finite() || clean_price <= 0.0 {
        return Err(Variant::Error(ExcelError::Num));
    }
    Ok(clean_price)
}

pub(super) fn bond_pricing_arguments(
    args: &[FormulaExpr],
    cells: &CellMap,
    name: &str,
) -> Result<(i64, i64, f64, f64, i32, i32), String> {
    if args.len() < 6 || args.len() > 7 {
        return Err(format!("{name} requires 6 or 7 arguments"));
    }
    let settlement = to_float(&evaluate(&args[0], cells)?)?;
    let maturity = to_float(&evaluate(&args[1], cells)?)?;
    let coupon_rate = to_float(&evaluate(&args[2], cells)?)?;
    let yield_rate = to_float(&evaluate(&args[3], cells)?)?;
    let _redemption = to_float(&evaluate(&args[4], cells)?)?;
    let frequency = to_float(&evaluate(&args[5], cells)?)?;
    let basis = if args.len() == 7 {
        to_float(&evaluate(&args[6], cells)?)?
    } else {
        0.0
    };
    if !settlement.is_finite()
        || !maturity.is_finite()
        || !frequency.is_finite()
        || !basis.is_finite()
        || settlement.fract() != 0.0
        || maturity.fract() != 0.0
        || maturity <= settlement
        || frequency.fract() != 0.0
        || !matches!(frequency as i32, 1 | 2 | 4)
        || basis.fract() != 0.0
        || !(0.0..=4.0).contains(&basis)
    {
        return Err(format!("{name}: invalid bond arguments"));
    }
    Ok((
        settlement as i64,
        maturity as i64,
        coupon_rate,
        yield_rate,
        frequency as i32,
        basis as i32,
    ))
}

pub(super) fn func_price(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let (settlement, maturity, coupon_rate, yield_rate, frequency, basis) =
        bond_pricing_arguments(args, cells, "PRICE")?;
    let redemption = to_float(&evaluate(&args[4], cells)?)?;
    match bond_price_for_yield(
        settlement,
        maturity,
        coupon_rate,
        yield_rate,
        redemption,
        frequency,
        basis,
    ) {
        Ok(value) => Ok(Variant::Float(value)),
        Err(error) => Ok(error),
    }
}

pub(super) fn func_yield(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 6 || args.len() > 7 {
        return Err("YIELD requires 6 or 7 arguments".into());
    }
    let settlement = to_float(&evaluate(&args[0], cells)?)?;
    let maturity = to_float(&evaluate(&args[1], cells)?)?;
    let coupon_rate = to_float(&evaluate(&args[2], cells)?)?;
    let target_price = to_float(&evaluate(&args[3], cells)?)?;
    let redemption = to_float(&evaluate(&args[4], cells)?)?;
    let frequency = to_float(&evaluate(&args[5], cells)?)?;
    let basis = if args.len() == 7 {
        to_float(&evaluate(&args[6], cells)?)?
    } else {
        0.0
    };
    if !settlement.is_finite()
        || !maturity.is_finite()
        || !coupon_rate.is_finite()
        || !target_price.is_finite()
        || !redemption.is_finite()
        || !frequency.is_finite()
        || !basis.is_finite()
        || settlement.fract() != 0.0
        || maturity.fract() != 0.0
        || maturity <= settlement
        || target_price <= 0.0
        || redemption <= 0.0
        || frequency.fract() != 0.0
        || !matches!(frequency as i32, 1 | 2 | 4)
        || basis.fract() != 0.0
        || !(0.0..=4.0).contains(&basis)
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let frequency = frequency as i32;
    let basis = basis as i32;
    let settlement_serial = settlement as i64;
    let maturity_serial = maturity as i64;
    let low = -(frequency as f64) + 1e-10;
    let high = 10.0;
    let low_price = bond_price_for_yield(
        settlement_serial,
        maturity_serial,
        coupon_rate,
        low,
        redemption,
        frequency,
        basis,
    )
    // Close to -100% per period the price overflows: it is above any target.
    .unwrap_or(f64::INFINITY);
    let high_price = bond_price_for_yield(
        settlement_serial,
        maturity_serial,
        coupon_rate,
        high,
        redemption,
        frequency,
        basis,
    )
    .unwrap_or(0.0);
    if target_price > low_price || target_price < high_price {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let mut lo = low;
    let mut hi = high;
    for _ in 0..100 {
        let mid = (lo + hi) / 2.0;
        let price = bond_price_for_yield(
            settlement_serial,
            maturity_serial,
            coupon_rate,
            mid,
            redemption,
            frequency,
            basis,
        )
        .unwrap_or(0.0);
        if price > target_price {
            lo = mid;
        } else {
            hi = mid;
        }
    }
    Ok(Variant::Float((lo + hi) / 2.0))
}

pub(super) struct OddFirstBondArgs {
    pub(super) settlement: i64,
    pub(super) maturity: i64,
    pub(super) issue: i64,
    pub(super) first_coupon: i64,
    pub(super) rate: f64,
    pub(super) price_or_yield: f64,
    pub(super) redemption: f64,
    pub(super) frequency: i32,
    pub(super) basis: i32,
}

pub(super) fn odd_first_price_for_yield(
    args: &OddFirstBondArgs,
    yield_rate: f64,
) -> Result<f64, Variant> {
    if args.issue >= args.settlement
        || args.settlement >= args.first_coupon
        || args.first_coupon > args.maturity
    {
        return Err(Variant::Error(ExcelError::Num));
    }
    if !args.rate.is_finite()
        || !yield_rate.is_finite()
        || !args.redemption.is_finite()
        || args.redemption <= 0.0
        || yield_rate <= -(args.frequency as f64)
    {
        return Err(Variant::Error(ExcelError::Num));
    }
    let months = 12 / args.frequency;
    let frequency = f64::from(args.frequency);
    // The odd first period, walked back from the first coupon in quasi coupon
    // periods: the interest the first coupon pays, the interest accrued by
    // settlement, and the periods from settlement to the first coupon.
    let (mut odd, mut accrued, mut left) = (0.0, 0.0, 0.0);
    let mut end = args.first_coupon;
    let mut back = 0;
    while end > args.issue {
        back += 1;
        if back > 10_000 {
            return Err(Variant::Error(ExcelError::Num));
        }
        let start = coupon_month_shift(args.first_coupon, -months * back);
        let normal = match args.basis {
            1 => coupon_day_count(start, end, 1),
            3 => 365.0 / frequency,
            _ => 360.0 / frequency,
        };
        if normal <= 0.0 {
            return Err(Variant::Error(ExcelError::Num));
        }
        let from = start.max(args.issue);
        // A whole quasi period pays one coupon whatever the basis counts.
        odd += if from == start {
            1.0
        } else {
            coupon_day_count(from, end, args.basis) / normal
        };
        if from < args.settlement {
            accrued += coupon_day_count(from, end.min(args.settlement), args.basis) / normal;
        }
        if start > args.settlement {
            left += 1.0;
        } else if end > args.settlement {
            left += coupon_day_count(args.settlement, end, args.basis) / normal;
        }
        end = start;
    }
    let coupon = args.redemption * args.rate / frequency;
    let rate_per_period = yield_rate / frequency;
    let mut payment = args.first_coupon;
    let mut dirty = 0.0;
    let mut period_index = 0_i32;
    while payment <= args.maturity {
        let amount = if period_index == 0 {
            coupon * odd
        } else {
            coupon
        } + if payment == args.maturity {
            args.redemption
        } else {
            0.0
        };
        dirty += amount / (1.0 + rate_per_period).powf(left + f64::from(period_index));
        period_index += 1;
        if period_index > 10_000 {
            return Err(Variant::Error(ExcelError::Num));
        }
        payment = coupon_month_shift(args.first_coupon, months * period_index);
    }
    let clean = dirty - coupon * accrued;
    if clean.is_finite() && clean > 0.0 {
        Ok(clean)
    } else {
        Err(Variant::Error(ExcelError::Num))
    }
}

pub(super) fn odd_first_arguments(
    args: &[FormulaExpr],
    cells: &CellMap,
    name: &str,
    price_form: bool,
) -> Result<OddFirstBondArgs, String> {
    if args.len() < 8 || args.len() > 9 {
        return Err(format!("{name} requires 8 or 9 arguments"));
    }
    let settlement = to_float(&evaluate(&args[0], cells)?)?;
    let maturity = to_float(&evaluate(&args[1], cells)?)?;
    let issue = to_float(&evaluate(&args[2], cells)?)?;
    let first_coupon = to_float(&evaluate(&args[3], cells)?)?;
    let rate = to_float(&evaluate(&args[4], cells)?)?;
    let price_or_yield = to_float(&evaluate(&args[5], cells)?)?;
    let redemption = to_float(&evaluate(&args[6], cells)?)?;
    let frequency = to_float(&evaluate(&args[7], cells)?)?;
    let basis = if args.len() == 9 {
        to_float(&evaluate(&args[8], cells)?)?
    } else {
        0.0
    };
    if !settlement.is_finite()
        || !maturity.is_finite()
        || !issue.is_finite()
        || !first_coupon.is_finite()
        || !rate.is_finite()
        || !price_or_yield.is_finite()
        || !redemption.is_finite()
        || !frequency.is_finite()
        || !basis.is_finite()
        || settlement.fract() != 0.0
        || maturity.fract() != 0.0
        || issue.fract() != 0.0
        || first_coupon.fract() != 0.0
        || frequency.fract() != 0.0
        || basis.fract() != 0.0
        || (!price_form && price_or_yield <= 0.0)
        || (price_form && price_or_yield <= -(frequency.max(1.0)))
        || redemption <= 0.0
        || !matches!(frequency as i32, 1 | 2 | 4)
        || !(0.0..=4.0).contains(&basis)
    {
        return Err(format!("{name}: invalid odd-first bond arguments"));
    }
    Ok(OddFirstBondArgs {
        settlement: settlement as i64,
        maturity: maturity as i64,
        issue: issue as i64,
        first_coupon: first_coupon as i64,
        rate,
        price_or_yield,
        redemption,
        frequency: frequency as i32,
        basis: basis as i32,
    })
}

pub(super) fn func_oddfprice(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let bond = odd_first_arguments(args, cells, "ODDFPRICE", true)?;
    match odd_first_price_for_yield(&bond, bond.price_or_yield) {
        Ok(value) => Ok(Variant::Float(value)),
        Err(error) => Ok(error),
    }
}

pub(super) fn func_oddfyield(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let bond = odd_first_arguments(args, cells, "ODDFYIELD", false)?;
    let low = -(bond.frequency as f64) + 1e-10;
    let high = 10.0;
    let low_price = odd_first_price_for_yield(&bond, low).unwrap_or(0.0);
    let high_price = odd_first_price_for_yield(&bond, high).unwrap_or(0.0);
    if bond.price_or_yield > low_price || bond.price_or_yield < high_price {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let mut lo = low;
    let mut hi = high;
    for _ in 0..100 {
        let mid = (lo + hi) / 2.0;
        let price = odd_first_price_for_yield(&bond, mid).unwrap_or(0.0);
        if price > bond.price_or_yield {
            lo = mid;
        } else {
            hi = mid;
        }
    }
    Ok(Variant::Float((lo + hi) / 2.0))
}

pub(super) struct OddLastBondArgs {
    pub(super) settlement: i64,
    pub(super) maturity: i64,
    pub(super) last_interest: i64,
    pub(super) rate: f64,
    pub(super) price_or_yield: f64,
    pub(super) redemption: f64,
    pub(super) frequency: i32,
    pub(super) basis: i32,
}

pub(super) fn odd_last_arguments(
    args: &[FormulaExpr],
    cells: &CellMap,
    name: &str,
    price_form: bool,
) -> Result<OddLastBondArgs, String> {
    if args.len() < 7 || args.len() > 8 {
        return Err(format!("{name} requires 7 or 8 arguments"));
    }
    let values = args[..7]
        .iter()
        .map(|arg| evaluate(arg, cells).and_then(|value| to_float(&value)))
        .collect::<Result<Vec<_>, _>>()?;
    let basis = if args.len() == 8 {
        to_float(&evaluate(&args[7], cells)?)?
    } else {
        0.0
    };
    let [
        settlement,
        maturity,
        last_interest,
        rate,
        price_or_yield,
        redemption,
        frequency,
    ] = values.as_slice()
    else {
        return Err(format!("{name}: invalid argument count"));
    };
    if !values.iter().all(|value| value.is_finite())
        || !basis.is_finite()
        || settlement.fract() != 0.0
        || maturity.fract() != 0.0
        || last_interest.fract() != 0.0
        || frequency.fract() != 0.0
        || (!price_form && *price_or_yield <= 0.0)
        || (price_form && *price_or_yield <= -frequency.max(1.0))
        || *redemption <= 0.0
        || !matches!(*frequency as i32, 1 | 2 | 4)
        || !(0.0..=4.0).contains(&basis)
    {
        return Err(format!("{name}: invalid odd-last bond arguments"));
    }
    Ok(OddLastBondArgs {
        settlement: *settlement as i64,
        maturity: *maturity as i64,
        last_interest: *last_interest as i64,
        rate: *rate,
        price_or_yield: *price_or_yield,
        redemption: *redemption,
        frequency: *frequency as i32,
        basis: basis as i32,
    })
}

/// The odd last period in units of a normal one: from the last coupon to
/// maturity, settlement to maturity, and the last coupon to settlement.
pub(super) fn odd_last_periods(args: &OddLastBondArgs) -> Result<(f64, f64, f64), Variant> {
    if args.settlement >= args.maturity || args.last_interest >= args.settlement {
        return Err(Variant::Error(ExcelError::Num));
    }
    let months = 12 / args.frequency;
    // Walked forward from the last coupon in quasi coupon periods. The
    // actual-day bases all measure each one against its own length.
    let (mut odd, mut left, mut accrued) = (0.0, 0.0, 0.0);
    let mut start = args.last_interest;
    for step in 1..=10_000 {
        let end = coupon_month_shift(args.last_interest, months * step);
        let normal = match args.basis {
            1..=3 => coupon_day_count(start, end, 1),
            _ => 360.0 / f64::from(args.frequency),
        };
        let count = |a, b| coupon_day_count(a, b, args.basis) / normal;
        let to = end.min(args.maturity);
        odd += count(start, to);
        if start < args.settlement {
            accrued += count(start, end.min(args.settlement));
        }
        if end > args.settlement {
            left += count(start.max(args.settlement), to);
        }
        if end >= args.maturity {
            return Ok((odd, left, accrued));
        }
        start = end;
    }
    Err(Variant::Error(ExcelError::Num))
}

pub(super) fn odd_last_price_for_yield(
    args: &OddLastBondArgs,
    yield_rate: f64,
) -> Result<f64, Variant> {
    let (odd, left, accrued) = odd_last_periods(args)?;
    let frequency = f64::from(args.frequency);
    let coupon = args.redemption * args.rate / frequency;
    let clean =
        (args.redemption + odd * coupon) / (1.0 + left * yield_rate / frequency) - accrued * coupon;
    if clean.is_finite() && clean > 0.0 {
        Ok(clean)
    } else {
        Err(Variant::Error(ExcelError::Num))
    }
}

pub(super) fn func_oddlprice(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let bond = odd_last_arguments(args, cells, "ODDLPRICE", true)?;
    match odd_last_price_for_yield(&bond, bond.price_or_yield) {
        Ok(value) => Ok(Variant::Float(value)),
        Err(error) => Ok(error),
    }
}

pub(super) fn func_oddlyield(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let bond = odd_last_arguments(args, cells, "ODDLYIELD", false)?;
    let (odd, left, accrued) = match odd_last_periods(&bond) {
        Ok(periods) => periods,
        Err(error) => return Ok(error),
    };
    let frequency = f64::from(bond.frequency);
    let coupon = bond.redemption * bond.rate / frequency;
    let paid = bond.price_or_yield + accrued * coupon;
    Ok(Variant::Float(
        (bond.redemption + odd * coupon - paid) / paid * frequency / left,
    ))
}

pub(super) fn func_pduration(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("PDURATION requires 3 arguments".into());
    }
    let rate = to_float(&evaluate(&args[0], cells)?)?;
    let present = to_float(&evaluate(&args[1], cells)?)?;
    let future = to_float(&evaluate(&args[2], cells)?)?;
    if !rate.is_finite()
        || !present.is_finite()
        || !future.is_finite()
        || rate <= -1.0
        || present <= 0.0
        || future <= 0.0
        || rate == 0.0
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let result = (future / present).ln() / (1.0 + rate).ln();
    if !result.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(result))
}

pub(super) fn func_pricedisc(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 4 || args.len() > 5 {
        return Err("PRICEDISC requires 4 or 5 arguments".into());
    }
    let settlement = to_float(&evaluate(&args[0], cells)?)?;
    let maturity = to_float(&evaluate(&args[1], cells)?)?;
    let discount = to_float(&evaluate(&args[2], cells)?)?;
    let redemption = to_float(&evaluate(&args[3], cells)?)?;
    let basis = if args.len() == 5 {
        to_float(&evaluate(&args[4], cells)?)?
    } else {
        0.0
    };
    let year_fraction = match bond_day_fraction(settlement, maturity, basis) {
        Ok(value) => value,
        Err(error) => return Ok(error),
    };
    if !discount.is_finite()
        || !redemption.is_finite()
        || !(0.0..1.0).contains(&discount)
        || redemption <= 0.0
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(
        redemption * (1.0 - discount * year_fraction),
    ))
}

pub(super) fn func_disc(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 4 || args.len() > 5 {
        return Err("DISC requires 4 or 5 arguments".into());
    }
    let settlement = to_float(&evaluate(&args[0], cells)?)?;
    let maturity = to_float(&evaluate(&args[1], cells)?)?;
    let price = to_float(&evaluate(&args[2], cells)?)?;
    let redemption = to_float(&evaluate(&args[3], cells)?)?;
    let basis = if args.len() == 5 {
        to_float(&evaluate(&args[4], cells)?)?
    } else {
        0.0
    };
    let year_fraction = match bond_day_fraction(settlement, maturity, basis) {
        Ok(value) => value,
        Err(error) => return Ok(error),
    };
    if !price.is_finite() || !redemption.is_finite() || price <= 0.0 || redemption <= 0.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(
        (redemption - price) / redemption / year_fraction,
    ))
}

pub(super) fn func_received(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 4 || args.len() > 5 {
        return Err("RECEIVED requires 4 or 5 arguments".into());
    }
    let settlement = to_float(&evaluate(&args[0], cells)?)?;
    let maturity = to_float(&evaluate(&args[1], cells)?)?;
    let investment = to_float(&evaluate(&args[2], cells)?)?;
    let discount = to_float(&evaluate(&args[3], cells)?)?;
    let basis = if args.len() == 5 {
        to_float(&evaluate(&args[4], cells)?)?
    } else {
        0.0
    };
    let year_fraction = match bond_day_fraction(settlement, maturity, basis) {
        Ok(value) => value,
        Err(error) => return Ok(error),
    };
    let denominator = 1.0 - discount * year_fraction;
    if !investment.is_finite()
        || !discount.is_finite()
        || investment <= 0.0
        || !(0.0..1.0).contains(&discount)
        || denominator <= 0.0
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(investment / denominator))
}

pub(super) fn func_yielddisc(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 4 || args.len() > 5 {
        return Err("YIELDDISC requires 4 or 5 arguments".into());
    }
    let settlement = to_float(&evaluate(&args[0], cells)?)?;
    let maturity = to_float(&evaluate(&args[1], cells)?)?;
    let price = to_float(&evaluate(&args[2], cells)?)?;
    let redemption = to_float(&evaluate(&args[3], cells)?)?;
    let basis = if args.len() == 5 {
        to_float(&evaluate(&args[4], cells)?)?
    } else {
        0.0
    };
    let year_fraction = match bond_day_fraction(settlement, maturity, basis) {
        Ok(value) => value,
        Err(error) => return Ok(error),
    };
    if !price.is_finite() || !redemption.is_finite() || price <= 0.0 || redemption <= 0.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float((redemption / price - 1.0) / year_fraction))
}

pub(super) fn func_tbillprice(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("TBILLPRICE requires 3 arguments".into());
    }
    let settlement = to_float(&evaluate(&args[0], cells)?)?;
    let maturity = to_float(&evaluate(&args[1], cells)?)?;
    let discount = to_float(&evaluate(&args[2], cells)?)?;
    let year_fraction = match bond_day_fraction(settlement, maturity, 2.0) {
        Ok(value) => value,
        Err(error) => return Ok(error),
    };
    if !discount.is_finite() || !(0.0..1.0).contains(&discount) {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(100.0 * (1.0 - discount * year_fraction)))
}

pub(super) fn func_tbillyield(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("TBILLYIELD requires 3 arguments".into());
    }
    let settlement = to_float(&evaluate(&args[0], cells)?)?;
    let maturity = to_float(&evaluate(&args[1], cells)?)?;
    let price = to_float(&evaluate(&args[2], cells)?)?;
    let year_fraction = match bond_day_fraction(settlement, maturity, 2.0) {
        Ok(value) => value,
        Err(error) => return Ok(error),
    };
    if !price.is_finite() || price <= 0.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float((100.0 - price) / price / year_fraction))
}

pub(super) fn func_tbilleq(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("TBILLEQ requires 3 arguments".into());
    }
    let settlement = to_float(&evaluate(&args[0], cells)?)?;
    let maturity = to_float(&evaluate(&args[1], cells)?)?;
    let discount = to_float(&evaluate(&args[2], cells)?)?;
    let days = match bond_day_fraction(settlement, maturity, 2.0) {
        Ok(value) => value * 360.0,
        Err(error) => return Ok(error),
    };
    let denominator = 360.0 - discount * days;
    if !discount.is_finite() || !(0.0..1.0).contains(&discount) || denominator <= 0.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let days = days.round();
    if days <= 182.0 {
        return Ok(Variant::Float(365.0 * discount / denominator));
    }
    // Past half a year the bill is compared with a note paying twice a year.
    let price = 1.0 - discount * days / 360.0;
    let (start, end) = (settlement as i64, maturity as i64);
    // 366 only for a bill of a full leap year, as Excel counts it.
    let year = if days > 365.0 && covers_leap_day(start, end) {
        366.0
    } else {
        365.0
    };
    let t = days / year;
    let root = (t * t - (2.0 * t - 1.0) * (1.0 - 1.0 / price)).sqrt();
    Ok(Variant::Float(2.0 * (root - t) / (2.0 * t - 1.0)))
}

pub(super) fn func_npv(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 {
        return Err("NPV requires at least 2 arguments".into());
    }
    let rate = to_float(&evaluate(&args[0], cells)?)?;
    let mut nums = Vec::new();
    for arg in &args[1..] {
        for_each_collected(arg, cells, |value| nums.extend(as_f64(value)))?;
        if array_too_large(nums.len(), 1) {
            return Err(array_limit_error("function arguments"));
        }
    }
    let result = nums
        .iter()
        .enumerate()
        .map(|(i, &v)| v / (1.0 + rate).powf((i + 1) as f64))
        .sum::<f64>();
    Ok(Variant::Float(result))
}

pub(super) fn func_irr(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() || args.len() > 2 {
        return Err("IRR requires 1 to 2 arguments".into());
    }
    let nums = collect_numbers(&args[0], cells)?;
    if nums.is_empty() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let guess = if args.len() >= 2 {
        to_float(&evaluate(&args[1], cells)?)?
    } else {
        0.1
    };
    // Newton-Raphson: find r where NPV = sum(v[i]/(1+r)^(i+1)) = 0
    let mut r = guess;
    for _ in 0..100 {
        // IRR: find r where sum(v[i]/(1+r)^i) = 0, i=0,1,...
        let f: f64 = nums
            .iter()
            .enumerate()
            .map(|(i, &v)| v / (1.0 + r).powf(i as f64))
            .sum();
        let df: f64 = nums
            .iter()
            .enumerate()
            .map(|(i, &v)| -(i as f64) * v / (1.0 + r).powf((i + 1) as f64))
            .sum();
        if df == 0.0 {
            break;
        }
        let delta = f / df;
        // A step to -100% or beyond goes halfway there instead.
        r = if r - delta <= -1.0 {
            (r - 1.0) / 2.0
        } else {
            r - delta
        };
        if delta.abs() < 1e-10 {
            return Ok(Variant::Float(r));
        }
    }
    Ok(Variant::Error(ExcelError::Num))
}

pub(super) fn func_mirr(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("MIRR requires 3 arguments".into());
    }
    let values = collect_values(&args[0], cells)?;
    let nums: Vec<f64> = values.iter().filter_map(as_f64).collect();
    let n = nums.len();
    if n < 2 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let finance_rate = to_float(&evaluate(&args[1], cells)?)?;
    let reinvest_rate = to_float(&evaluate(&args[2], cells)?)?;
    // PV of negative cash flows at finance_rate
    let pv_neg: f64 = nums
        .iter()
        .enumerate()
        .map(|(i, &v)| {
            if v < 0.0 {
                v / (1.0 + finance_rate).powf(i as f64)
            } else {
                0.0
            }
        })
        .sum();
    // FV of positive cash flows at reinvest_rate
    let fv_pos: f64 = nums
        .iter()
        .enumerate()
        .map(|(i, &v)| {
            if v > 0.0 {
                v * (1.0 + reinvest_rate).powf((n - 1 - i) as f64)
            } else {
                0.0
            }
        })
        .sum();
    if pv_neg == 0.0 || fv_pos == 0.0 {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    let result = (fv_pos / (-pv_neg)).powf(1.0 / (n - 1) as f64) - 1.0;
    Ok(Variant::Float(result))
}

pub(super) fn func_xnpv(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("XNPV requires 3 arguments".into());
    }
    let rate = to_float(&evaluate(&args[0], cells)?)?;
    let values = collect_values(&args[1], cells)?;
    let dates = collect_values(&args[2], cells)?;
    if values.len() != dates.len() || values.is_empty() {
        return Ok(Variant::Error(ExcelError::Value));
    }
    let d0 = match as_f64(&dates[0]) {
        Some(d) => d,
        None => return Ok(Variant::Error(ExcelError::Value)),
    };
    let mut result = 0.0;
    for (v, d) in values.iter().zip(dates.iter()) {
        let val = match as_f64(v) {
            Some(x) => x,
            None => return Ok(Variant::Error(ExcelError::Value)),
        };
        let date = match as_f64(d) {
            Some(x) => x,
            None => return Ok(Variant::Error(ExcelError::Value)),
        };
        let exp = (date - d0) / 365.0;
        result += val / (1.0 + rate).powf(exp);
    }
    Ok(Variant::Float(result))
}

pub(super) fn func_xirr(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 || args.len() > 3 {
        return Err("XIRR requires 2 to 3 arguments".into());
    }
    let values = collect_values(&args[0], cells)?;
    let dates = collect_values(&args[1], cells)?;
    if values.len() != dates.len() || values.is_empty() {
        return Ok(Variant::Error(ExcelError::Value));
    }
    let guess = if args.len() >= 3 {
        to_float(&evaluate(&args[2], cells)?)?
    } else {
        0.1
    };
    let d0 = match as_f64(&dates[0]) {
        Some(d) => d,
        None => return Ok(Variant::Error(ExcelError::Value)),
    };
    // Collect numeric pairs only (skip rows where either value is non-numeric, matching Excel)
    let pairs: Vec<(f64, f64)> = values
        .iter()
        .zip(dates.iter())
        .filter_map(|(v, d)| Some((as_f64(v)?, as_f64(d)?)))
        .collect();
    if pairs.is_empty() {
        return Ok(Variant::Error(ExcelError::Value));
    }
    let nums: Vec<f64> = pairs.iter().map(|(v, _)| *v).collect();
    let days: Vec<f64> = pairs.iter().map(|(_, d)| (d - d0) / 365.0).collect();
    let mut r = guess;
    for _ in 0..100 {
        let f: f64 = nums
            .iter()
            .zip(days.iter())
            .map(|(&v, &t)| v / (1.0 + r).powf(t))
            .sum();
        let df: f64 = nums
            .iter()
            .zip(days.iter())
            .map(|(&v, &t)| -t * v / (1.0 + r).powf(t + 1.0))
            .sum();
        if df == 0.0 {
            break;
        }
        let delta = f / df;
        r -= delta;
        if delta.abs() < 1e-10 {
            return Ok(Variant::Float(r));
        }
    }
    Ok(Variant::Error(ExcelError::Num))
}

pub(super) fn func_sln(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("SLN requires 3 arguments".into());
    }
    let cost = to_float(&evaluate(&args[0], cells)?)?;
    let salvage = to_float(&evaluate(&args[1], cells)?)?;
    let life = to_float(&evaluate(&args[2], cells)?)?;
    if life <= 0.0 {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    Ok(Variant::Float((cost - salvage) / life))
}

pub(super) fn func_syd(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 4 {
        return Err("SYD requires 4 arguments".into());
    }
    let cost = to_float(&evaluate(&args[0], cells)?)?;
    let salvage = to_float(&evaluate(&args[1], cells)?)?;
    let life = to_float(&evaluate(&args[2], cells)?)?;
    let period = to_float(&evaluate(&args[3], cells)?)?;
    if life <= 0.0 || period <= 0.0 || period > life {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(
        (cost - salvage) * (life - period + 1.0) * 2.0 / (life * (life + 1.0)),
    ))
}

pub(super) fn func_ddb(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 4 || args.len() > 5 {
        return Err("DDB requires 4 or 5 arguments".into());
    }
    let cost = to_float(&evaluate(&args[0], cells)?)?;
    let salvage = to_float(&evaluate(&args[1], cells)?)?;
    let life = to_float(&evaluate(&args[2], cells)?)?;
    let period = to_float(&evaluate(&args[3], cells)?)?;
    let factor = if args.len() == 5 {
        to_float(&evaluate(&args[4], cells)?)?
    } else {
        2.0
    };
    if cost < 0.0 || salvage < 0.0 || life <= 0.0 || period <= 0.0 || period > life || factor <= 0.0
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let mut book = cost;
    let mut depreciation = 0.0;
    if period > MAX_PERIODS as f64 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    for _ in 1..=(period.ceil() as i64) {
        depreciation = (book * factor / life).min((book - salvage).max(0.0));
        book -= depreciation;
    }
    Ok(Variant::Float(depreciation))
}

/// Depreciation between `start` and `end` of an asset declining by
/// `factor / life` a period, or in a straight line over what is left of
/// `straight_life` once that is faster.
fn vdb_span(
    cost: f64,
    salvage: f64,
    (life, straight_life): (f64, f64),
    (start, end): (f64, f64),
    factor: f64,
    no_switch: bool,
) -> f64 {
    let mut book = cost;
    let mut depreciation = 0.0;
    for period in 0..end.ceil() as usize {
        let period_start = period as f64;
        let overlap = (end.min(period_start + 1.0) - start.max(period_start)).max(0.0);
        let declining = book * factor / life;
        let straight = if straight_life > period_start {
            (book - salvage).max(0.0) / (straight_life - period_start)
        } else {
            0.0
        };
        let full = if overlap == 0.0 || no_switch || declining >= straight {
            declining
        } else {
            straight
        }
        .min((book - salvage).max(0.0));
        depreciation += full * overlap;
        book -= full;
    }
    depreciation
}

pub(super) fn func_vdb(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 5 || args.len() > 7 {
        return Err("VDB requires 5 to 7 arguments".into());
    }
    let cost = to_float(&evaluate(&args[0], cells)?)?;
    let salvage = to_float(&evaluate(&args[1], cells)?)?;
    let life = to_float(&evaluate(&args[2], cells)?)?;
    let start_period = to_float(&evaluate(&args[3], cells)?)?;
    let end_period = to_float(&evaluate(&args[4], cells)?)?;
    let factor = if args.len() >= 6 {
        to_float(&evaluate(&args[5], cells)?)?
    } else {
        2.0
    };
    let no_switch = if args.len() == 7 {
        let value = to_float(&evaluate(&args[6], cells)?)?;
        if !value.is_finite() || (value != 0.0 && value != 1.0) {
            return Ok(Variant::Error(ExcelError::Num));
        }
        value == 1.0
    } else {
        false
    };
    if !cost.is_finite()
        || !salvage.is_finite()
        || !life.is_finite()
        || !start_period.is_finite()
        || !end_period.is_finite()
        || !factor.is_finite()
        || cost < 0.0
        || salvage < 0.0
        || salvage > cost
        || life <= 0.0
        || start_period < 0.0
        || end_period <= start_period
        || end_period > life
        || factor <= 0.0
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    if end_period > MAX_PERIODS as f64 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    // Switching to straight line from a fractional start, Excel counts whole
    // periods from the start, on the value left there.
    let depreciation = if !no_switch && start_period.fract() != 0.0 {
        let before = vdb_span(
            cost,
            salvage,
            (life, life),
            (0.0, start_period),
            factor,
            false,
        );
        vdb_span(
            cost - before,
            salvage,
            (life, life - start_period),
            (0.0, end_period - start_period),
            factor,
            false,
        )
    } else {
        vdb_span(
            cost,
            salvage,
            (life, life),
            (start_period, end_period),
            factor,
            no_switch,
        )
    };
    if depreciation.is_finite() {
        Ok(Variant::Float(depreciation))
    } else {
        Ok(Variant::Error(ExcelError::Num))
    }
}

pub(super) fn func_db(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 4 || args.len() > 5 {
        return Err("DB requires 4 or 5 arguments".into());
    }
    let cost = to_float(&evaluate(&args[0], cells)?)?;
    let salvage = to_float(&evaluate(&args[1], cells)?)?;
    let life = to_float(&evaluate(&args[2], cells)?)?;
    let period = to_float(&evaluate(&args[3], cells)?)?;
    let month = if args.len() == 5 {
        to_float(&evaluate(&args[4], cells)?)?
    } else {
        12.0
    };
    // A positive fractional period below one still refers to the first
    // period. A short first year leaves a partial year after the useful life.
    let month = month.trunc();
    let years = period.trunc().max(1.0);
    let last_year = life.trunc() + if month < 12.0 { 1.0 } else { 0.0 };
    if ![cost, salvage, life, period, month]
        .into_iter()
        .all(f64::is_finite)
        || cost < 0.0
        || salvage < 0.0
        || life <= 0.0
        || period <= 0.0
        || !(1.0..=12.0).contains(&month)
        || years > last_year
        || years > MAX_PERIODS as f64
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    if cost == 0.0 {
        return Ok(Variant::Float(0.0));
    }
    let factor = ((1.0 - (salvage / cost).powf(1.0 / life)) * 1000.0).round() / 1000.0;
    let mut book = cost;
    let mut depreciation = 0.0;
    for year in 1..=years as i64 {
        let months = if year == 1 { month } else { 12.0 };
        // A first year cut short leaves its other months for one extra year.
        let months = if year as f64 > life {
            12.0 - month
        } else {
            months
        };
        depreciation = book * factor * months / 12.0;
        book -= depreciation;
    }
    Ok(Variant::Float(depreciation))
}

pub(super) fn func_amorlinc(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 7 {
        return Err("AMORLINC requires 7 arguments".into());
    }
    let cost = to_float(&evaluate(&args[0], cells)?)?;
    let purchased = to_float(&evaluate(&args[1], cells)?)?;
    let first_period = to_float(&evaluate(&args[2], cells)?)?;
    let salvage = to_float(&evaluate(&args[3], cells)?)?;
    let period = to_float(&evaluate(&args[4], cells)?)?;
    let rate = to_float(&evaluate(&args[5], cells)?)?;
    let basis = to_float(&evaluate(&args[6], cells)?)?;
    if !cost.is_finite()
        || !purchased.is_finite()
        || !first_period.is_finite()
        || !salvage.is_finite()
        || !period.is_finite()
        || !rate.is_finite()
        || !basis.is_finite()
        || purchased.fract() != 0.0
        || first_period.fract() != 0.0
        || purchased >= first_period
        || cost < 0.0
        || salvage < 0.0
        || salvage > cost
        || period < 0.0
        || period.fract() != 0.0
        || rate < 0.0
        || basis.fract() != 0.0
        || !(0.0..=4.0).contains(&basis)
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let purchased = purchased as i64;
    let first_period = first_period as i64;
    let period = period as u64;
    let basis = basis as i32;
    let first_depreciation = cost * rate * year_fraction(purchased, first_period, basis);
    let regular_depreciation = cost * rate;
    let prior = if period == 0 {
        0.0
    } else {
        first_depreciation + regular_depreciation * (period - 1) as f64
    };
    let depreciation = if period == 0 {
        first_depreciation
    } else {
        regular_depreciation
    };
    Ok(Variant::Float(
        depreciation.min((cost - salvage - prior).max(0.0)),
    ))
}

pub(super) fn func_amordegrc(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 7 {
        return Err("AMORDEGRC requires 7 arguments".into());
    }
    let cost = to_float(&evaluate(&args[0], cells)?)?;
    let purchased = to_float(&evaluate(&args[1], cells)?)?;
    let first_period = to_float(&evaluate(&args[2], cells)?)?;
    let salvage = to_float(&evaluate(&args[3], cells)?)?;
    let period = to_float(&evaluate(&args[4], cells)?)?;
    let rate = to_float(&evaluate(&args[5], cells)?)?;
    let basis = to_float(&evaluate(&args[6], cells)?)?;
    if !cost.is_finite()
        || !purchased.is_finite()
        || !first_period.is_finite()
        || !salvage.is_finite()
        || !period.is_finite()
        || !rate.is_finite()
        || !basis.is_finite()
        || purchased.fract() != 0.0
        || first_period.fract() != 0.0
        || purchased >= first_period
        || cost < 0.0
        || salvage < 0.0
        || salvage > cost
        || period < 0.0
        || period.fract() != 0.0
        || rate <= 0.0
        || basis.fract() != 0.0
        || !(0.0..=4.0).contains(&basis)
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let purchased = purchased as i64;
    let first_period = first_period as i64;
    let period = period as u64;
    let basis = basis as i32;
    let life = 1.0 / rate;
    let factor = if life < 3.0 {
        1.0
    } else if life < 5.0 {
        1.5
    } else if life <= 6.0 {
        2.0
    } else {
        2.5
    };
    let rate = rate * factor;
    let mut depreciation = (cost * rate * year_fraction(purchased, first_period, basis)).round();
    let mut book = cost - depreciation;
    let mut rest = book - salvage;
    for current in 0..period.min(MAX_PERIODS as u64) {
        depreciation = (rate * book).round();
        rest -= depreciation;
        if rest < 0.0 {
            // The last two periods share what is left.
            return Ok(Variant::Float(if period - current <= 1 {
                (book * 0.5).round()
            } else {
                0.0
            }));
        }
        book -= depreciation;
    }
    Ok(Variant::Float(depreciation))
}

pub(super) fn func_effect(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("EFFECT requires 2 arguments".into());
    }
    let nominal = to_float(&evaluate(&args[0], cells)?)?;
    let periods = to_float(&evaluate(&args[1], cells)?)?;
    if periods < 1.0 || periods.fract() != 0.0 || !nominal.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(
        (1.0 + nominal / periods).powf(periods) - 1.0,
    ))
}

pub(super) fn func_nominal(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("NOMINAL requires 2 arguments".into());
    }
    let effective = to_float(&evaluate(&args[0], cells)?)?;
    let periods = to_float(&evaluate(&args[1], cells)?)?;
    if periods < 1.0 || periods.fract() != 0.0 || effective <= -1.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(
        periods * ((1.0 + effective).powf(1.0 / periods) - 1.0),
    ))
}

pub(super) fn func_rri(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("RRI requires 3 arguments".into());
    }
    let nper = to_float(&evaluate(&args[0], cells)?)?;
    let pv = to_float(&evaluate(&args[1], cells)?)?;
    let fv = to_float(&evaluate(&args[2], cells)?)?;
    if nper <= 0.0 || pv <= 0.0 || fv <= 0.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float((fv / pv).powf(1.0 / nper) - 1.0))
}
