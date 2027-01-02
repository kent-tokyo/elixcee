//! Date and time functions.

use super::*;

// ── Date/Time functions ───────────────────────────────────────────────────────

pub(super) fn func_year(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("YEAR requires 1 argument".into());
    }
    let serial = to_float(&evaluate(&args[0], cells)?)?;
    if serial < 0.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let s = serial as i64;
    Ok(Variant::Integer(serial_to_ymd(s).0 as i64))
}

pub(super) fn func_month(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("MONTH requires 1 argument".into());
    }
    let serial = to_float(&evaluate(&args[0], cells)?)?;
    if serial < 0.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let s = serial as i64;
    Ok(Variant::Integer(serial_to_ymd(s).1 as i64))
}

pub(super) fn func_day(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("DAY requires 1 argument".into());
    }
    let serial = to_float(&evaluate(&args[0], cells)?)?;
    if serial < 0.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let s = serial as i64;
    Ok(Variant::Integer(serial_to_ymd(s).2 as i64))
}

pub(super) fn func_weekday(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() || args.len() > 2 {
        return Err("WEEKDAY requires 1 or 2 arguments".into());
    }
    let serial = to_float(&evaluate(&args[0], cells)?)? as i64;
    let return_type = if args.len() == 2 {
        integer_mode_arg(to_float(&evaluate(&args[1], cells)?)?, "WEEKDAY")?
    } else {
        1
    };
    // serial_weekday: 0=Sun,1=Mon,...,5=Fri,6=Sat
    let wd = serial_weekday(serial);
    let result = match return_type {
        1 => wd + 1,            // Sun=1..Sat=7
        2 => (wd + 6) % 7 + 1,  // Mon=1..Sun=7
        3 => (wd + 6) % 7,      // Mon=0..Sun=6
        11 => (wd + 6) % 7 + 1, // Mon=1..Sun=7
        12 => (wd + 5) % 7 + 1, // Tue=1..Mon=7
        13 => (wd + 4) % 7 + 1, // Wed=1..Tue=7
        14 => (wd + 3) % 7 + 1, // Thu=1..Wed=7
        15 => (wd + 2) % 7 + 1, // Fri=1..Thu=7
        16 => (wd + 1) % 7 + 1, // Sat=1..Fri=7
        17 => wd + 1,           // Sun=1..Sat=7
        _ => return Err(format!("WEEKDAY: unsupported return_type {}", return_type)),
    };
    Ok(Variant::Integer(result as i64))
}

/// ISO 8601 week number (internal helper, used by ISOWEEKNUM and WEEKNUM type 21).
pub(super) fn iso_weeknum_impl(serial: i64) -> i64 {
    let (y, _, _) = serial_to_ymd(serial);
    let iso_dow = ((serial_weekday(serial) + 6) % 7 + 1) as i64; // 1=Mon..7=Sun
    let jan1 = date_to_serial(y, 1, 1);
    let doy = serial - jan1 + 1;
    let week = (doy - iso_dow + 10) / 7;
    if week < 1 {
        iso_weeknum_impl(date_to_serial(y - 1, 12, 31))
    } else if week > 52 {
        let dec31 = date_to_serial(y, 12, 31);
        let iso_dow_dec31 = ((serial_weekday(dec31) + 6) % 7 + 1) as i64;
        if iso_dow_dec31 >= 4 { week } else { 1 }
    } else {
        week
    }
}

pub(super) fn func_isoweeknum(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("ISOWEEKNUM requires 1 argument".into());
    }
    let serial = to_float(&evaluate(&args[0], cells)?)? as i64;
    Ok(Variant::Integer(iso_weeknum_impl(serial)))
}

pub(super) fn func_weeknum(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() || args.len() > 2 {
        return Err("WEEKNUM requires 1 or 2 arguments".into());
    }
    let serial = to_float(&evaluate(&args[0], cells)?)? as i64;
    let return_type = if args.len() == 2 {
        let mode = to_float(&evaluate(&args[1], cells)?)?;
        if mode < 0.0 {
            return Ok(Variant::Error(ExcelError::Num));
        }
        integer_mode_arg(mode, "WEEKNUM")?
    } else {
        1
    };
    if return_type == 21 {
        return Ok(Variant::Integer(iso_weeknum_impl(serial)));
    }
    let (y, _, _) = serial_to_ymd(serial);
    let jan1 = date_to_serial(y, 1, 1);
    let doy = serial - jan1 + 1;
    let dow_jan1 = serial_weekday(jan1); // 0=Sun..6=Sat
    let offset: u32 = match return_type {
        1 | 17 => dow_jan1,           // Sun-start
        2 | 11 => (dow_jan1 + 6) % 7, // Mon-start
        12 => (dow_jan1 + 5) % 7,     // Tue-start
        13 => (dow_jan1 + 4) % 7,     // Wed-start
        14 => (dow_jan1 + 3) % 7,     // Thu-start
        15 => (dow_jan1 + 2) % 7,     // Fri-start
        16 => (dow_jan1 + 1) % 7,     // Sat-start
        _ => return Ok(Variant::Error(ExcelError::Num)),
    };
    Ok(Variant::Integer((doy - 1 + offset as i64) / 7 + 1))
}

pub(super) fn func_days(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("DAYS requires 2 arguments".into());
    }
    let end = to_float(&evaluate(&args[0], cells)?)? as i64;
    let start = to_float(&evaluate(&args[1], cells)?)? as i64;
    Ok(Variant::Integer(end - start))
}

pub(super) fn days360_serial(start: i64, end: i64, european: bool) -> i64 {
    let (y1, m1, mut d1) = serial_to_ymd(start);
    let (y2, m2, mut d2) = serial_to_ymd(end);
    if !european {
        if d1 == 31 || (m1 == 2 && d1 == days_in_month(y1, m1)) {
            d1 = 30;
        }
        if d2 == 31 && d1 >= 30 {
            d2 = 30;
        }
    } else {
        if d1 == 31 {
            d1 = 30;
        }
        if d2 == 31 {
            d2 = 30;
        }
    }
    (y2 - y1) as i64 * 360 + (m2 as i64 - m1 as i64) * 30 + d2 as i64 - d1 as i64
}

pub(super) fn func_days360(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 || args.len() > 3 {
        return Err("DAYS360 requires 2 or 3 arguments".into());
    }
    let start = to_float(&evaluate(&args[0], cells)?)? as i64;
    let end = to_float(&evaluate(&args[1], cells)?)? as i64;
    let method = if args.len() == 3 {
        is_truthy(&evaluate(&args[2], cells)?)
    } else {
        false
    };
    Ok(Variant::Integer(days360_serial(start, end, method)))
}

pub(super) fn func_yearfrac(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 || args.len() > 3 {
        return Err("YEARFRAC requires 2 or 3 arguments".into());
    }
    let start = to_float(&evaluate(&args[0], cells)?)? as i64;
    let end = to_float(&evaluate(&args[1], cells)?)? as i64;
    let basis = if args.len() == 3 {
        to_float(&evaluate(&args[2], cells)?)? as i32
    } else {
        0
    };
    if !(0..=4).contains(&basis) {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(super::financial::year_fraction(
        start, end, basis,
    )))
}

pub(super) fn func_edate(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("EDATE requires 2 arguments".into());
    }
    let start = to_float(&evaluate(&args[0], cells)?)? as i64;
    let months = to_float(&evaluate(&args[1], cells)?)? as i32;
    let (mut y, mut m, d) = serial_to_ymd(start);
    let total = (m as i32 - 1) + months;
    y += total.div_euclid(12);
    m = (total.rem_euclid(12) + 1) as u32;
    let d_clamped = d.min(days_in_month(y, m));
    Ok(Variant::Date(date_to_serial(y, m, d_clamped)))
}

pub(super) fn func_datedif(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("DATEDIF requires 3 arguments".into());
    }
    let s1 = to_float(&evaluate(&args[0], cells)?)? as i64;
    let s2 = to_float(&evaluate(&args[1], cells)?)? as i64;
    let unit = to_str(&evaluate(&args[2], cells)?).to_uppercase();
    if s1 > s2 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let (y1, m1, d1) = serial_to_ymd(s1);
    let (y2, m2, d2) = serial_to_ymd(s2);
    let result = match unit.as_str() {
        "Y" => (y2 - y1 - if (m2, d2) < (m1, d1) { 1 } else { 0 }) as i64,
        "M" => {
            let mut months = (y2 - y1) * 12 + (m2 as i32 - m1 as i32);
            if d2 < d1 {
                months -= 1;
            }
            months as i64
        }
        "D" => s2 - s1,
        "MD" => {
            let d2i = d2 as i32;
            let d1i = d1 as i32;
            if d2i >= d1i {
                (d2i - d1i) as i64
            } else {
                // Excel counts from DATE(end year, end month - 1, start day),
                // letting a day past that month's end roll forward (so
                // 31-Jan to 1-Mar gives -2, as in Excel).
                let (py, pm) = if m2 == 1 { (y2 - 1, 12) } else { (y2, m2 - 1) };
                let dim = days_in_month(py, pm);
                let base = if d1 <= dim {
                    date_to_serial(py, pm, d1)
                } else {
                    date_to_serial(y2, m2, d1 - dim)
                };
                s2 - base
            }
        }
        "YM" => {
            let mut m = m2 as i32 - m1 as i32;
            if m < 0 {
                m += 12;
            }
            if d2 < d1 {
                m -= 1;
                if m < 0 {
                    m += 12;
                }
            }
            m as i64
        }
        "YD" => {
            let year = y2 - i32::from((m2, d2) < (m1, d1));
            let mut base = date_to_serial(year, m1, d1);
            if (m1, d1) == (2, 29) && days_in_month(year, 2) == 28 {
                // In a non-leap anniversary year Excel starts counting
                // from March 1 until a full month has elapsed, then
                // counts the remainder from February 28.
                let before_first_month = year == y2 && m2 == 3 && d2 < 29;
                if !before_first_month {
                    base -= 1;
                }
            }
            s2 - base
        }
        u => return Err(format!("DATEDIF: unknown unit '{}'", u)),
    };
    Ok(Variant::Integer(result))
}

pub(super) fn func_datevalue(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("DATEVALUE requires 1 argument".into());
    }
    let original = to_str(&evaluate(&args[0], cells)?);
    let trimmed = original.trim();
    let date_part = trimmed
        .split_once('T')
        .filter(|(_, time)| time.contains(':'))
        .map(|(date, _)| date)
        .or_else(|| {
            trimmed
                .split_once('t')
                .filter(|(_, time)| time.contains(':'))
                .map(|(date, _)| date)
        })
        .or_else(|| {
            trimmed
                .find(' ')
                .and_then(|index| trimmed[index..].contains(':').then_some(&trimmed[..index]))
        })
        .unwrap_or(trimmed);
    if let Some(serial) = super::text_number::date(date_part) {
        return Ok(Variant::Date(serial as i64));
    }
    let named_tokens: Vec<&str> = date_part
        .split(|c: char| c == ',' || c.is_ascii_whitespace())
        .filter(|token| !token.is_empty())
        .collect();
    if named_tokens.len() == 3 {
        let named_date = if let Some(month) = english_month_number(named_tokens[0]) {
            named_tokens[1]
                .parse::<f64>()
                .ok()
                .zip(named_tokens[2].parse::<f64>().ok())
                .map(|(day, year)| (year, month, day))
        } else if let Some(month) = english_month_number(named_tokens[1]) {
            named_tokens[0]
                .parse::<f64>()
                .ok()
                .zip(named_tokens[2].parse::<f64>().ok())
                .map(|(day, year)| (year, month, day))
        } else {
            None
        };
        if let Some((year, month, day)) = named_date {
            return normalize_date_components(year, month, day);
        }
    }
    let separator = if date_part.contains('/') {
        '/'
    } else if date_part.contains('-') {
        '-'
    } else if date_part.contains('.') {
        '.'
    } else {
        return Err(format!("DATEVALUE: cannot parse '{}'", original));
    };
    let parts: Vec<&str> = date_part.split(separator).collect();
    if parts.len() != 3 {
        return Err(format!("DATEVALUE: cannot parse '{}'", original));
    }
    let parsed = (|| {
        Some((
            parts[0].trim().parse::<f64>().ok()?,
            parts[1].trim().parse::<f64>().ok()?,
            parts[2].trim().parse::<f64>().ok()?,
        ))
    })();
    match parsed {
        // A day the month doesn't have is not a date.
        Some((year, month, day))
            if (1.0..=12.0).contains(&month)
                && day >= 1.0
                && day <= f64::from(days_in_month(year as i32, month as u32)) =>
        {
            normalize_date_components(year, month, day)
        }
        Some(_) => Ok(Variant::Error(ExcelError::Value)),
        None => Err(format!("DATEVALUE: cannot parse '{}'", original)),
    }
}

pub(super) fn func_now(args: &[FormulaExpr], _cells: &CellMap) -> Result<Variant, String> {
    if !args.is_empty() {
        return Err("NOW takes no arguments".into());
    }
    let secs = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .unwrap_or_default()
        .as_secs();
    let unix_days = secs / 86400;
    let frac = (secs % 86400) as f64 / 86400.0;
    Ok(Variant::Float(unix_days as f64 + 25569.0 + frac))
}

pub(super) fn func_time_fn(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("TIME requires 3 arguments".into());
    }
    let h = to_float(&evaluate(&args[0], cells)?)?;
    let m = to_float(&evaluate(&args[1], cells)?)?;
    let s = to_float(&evaluate(&args[2], cells)?)?;
    let seconds = h.trunc() * 3600.0 + m.trunc() * 60.0 + s.trunc();
    if seconds < 0.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(seconds % 86400.0 / 86400.0))
}

pub(super) fn func_timevalue(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("TIMEVALUE requires 1 argument".into());
    }
    let original = to_str(&evaluate(&args[0], cells)?);
    let trimmed = original.trim();
    match super::text_number::text_to_number(trimmed).filter(|_| trimmed.contains(':')) {
        Some(serial) => Ok(Variant::Float(serial.fract())),
        None => Err(format!("TIMEVALUE: cannot parse '{}'", original)),
    }
}

pub(super) fn serial_frac(v: f64) -> f64 {
    v.fract().abs()
}

/// HOUR, MINUTE and SECOND: part `(seconds / unit) % wrap` of the time of
/// day, rounded to the nearest second.
fn clock_part(
    args: &[FormulaExpr],
    cells: &CellMap,
    name: &str,
    unit: i64,
    wrap: i64,
) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err(format!("{name} requires 1 argument"));
    }
    let v = to_float(&evaluate(&args[0], cells)?)?;
    if v < 0.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let seconds = (serial_frac(v) * 86400.0).round() as i64;
    Ok(Variant::Integer(seconds / unit % wrap))
}

pub(super) fn func_hour(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    clock_part(args, cells, "HOUR", 3600, 24)
}

pub(super) fn func_minute(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    clock_part(args, cells, "MINUTE", 60, 60)
}

pub(super) fn func_second(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    clock_part(args, cells, "SECOND", 1, 60)
}

pub(super) fn parse_weekend_mask(v: &Variant) -> Result<[bool; 7], String> {
    // Returns [Mon,Tue,Wed,Thu,Fri,Sat,Sun] true = is weekend
    match v {
        Variant::Str(s)
            if s.chars().count() == 7
                && s.chars().all(|character| matches!(character, '0' | '1')) =>
        {
            let mut mask = [false; 7];
            for (i, c) in s.chars().enumerate() {
                mask[i] = c == '1';
            }
            Ok(mask)
        }
        Variant::Str(_) => {
            Err("NETWORKDAYS.INTL: weekend mask must contain seven 0/1 characters".into())
        }
        _ => {
            let number = to_float(v)?;
            if !number.is_finite() || number.fract() != 0.0 {
                return Err("NETWORKDAYS.INTL: weekend code must be an integer".into());
            }
            let n = number as u32;
            Ok(match n {
                1 => [false, false, false, false, false, true, true],
                2 => [true, false, false, false, false, false, true],
                3 => [true, true, false, false, false, false, false],
                4 => [false, true, true, false, false, false, false],
                5 => [false, false, true, true, false, false, false],
                6 => [false, false, false, true, true, false, false],
                7 => [false, false, false, false, true, true, false],
                11 => [false, false, false, false, false, false, true],
                12 => [true, false, false, false, false, false, false],
                13 => [false, true, false, false, false, false, false],
                14 => [false, false, true, false, false, false, false],
                15 => [false, false, false, true, false, false, false],
                16 => [false, false, false, false, true, false, false],
                17 => [false, false, false, false, false, true, false],
                _ => return Err(format!("NETWORKDAYS.INTL: invalid weekend {}", n)),
            })
        }
    }
}

/// Longest day range walked one by one; Excel's last date is 2,958,465.
pub(super) const MAX_DAY_SPAN: i64 = 3_000_000;

pub(super) fn is_weekend_intl(serial: i64, mask: &[bool; 7]) -> bool {
    // serial_weekday: 0=Sun,1=Mon,...,5=Fri,6=Sat
    // mask: [Mon,Tue,Wed,Thu,Fri,Sat,Sun]
    let wd = serial_weekday(serial) as usize;
    let mask_idx = (wd + 6) % 7; // convert: 0=Sun→6, 1=Mon→0, ..., 6=Sat→5
    mask[mask_idx]
}

/// The working days in `lo..=hi`: whole weeks are counted at once, then the
/// few days left over, and the holidays that fall on a working day are taken
/// off.
pub(super) fn count_workdays(
    lo: i64,
    hi: i64,
    mask: &[bool; 7],
    holidays: &std::collections::HashSet<i64>,
) -> i64 {
    let days = hi - lo + 1;
    let weeks = days / 7;
    let per_week = mask.iter().filter(|&&weekend| !weekend).count() as i64;
    let rest = (lo + weeks * 7..=hi)
        .filter(|&d| !is_weekend_intl(d, mask))
        .count() as i64;
    let taken = holidays
        .iter()
        .filter(|&&d| lo <= d && d <= hi && !is_weekend_intl(d, mask))
        .count() as i64;
    weeks * per_week + rest - taken
}

pub(super) fn func_networkdays_intl(
    args: &[FormulaExpr],
    cells: &CellMap,
) -> Result<Variant, String> {
    if args.len() < 2 || args.len() > 4 {
        return Err("NETWORKDAYS.INTL requires 2 to 4 arguments".into());
    }
    let start = to_float(&evaluate(&args[0], cells)?)? as i64;
    let end = to_float(&evaluate(&args[1], cells)?)? as i64;
    let mask = if args.len() >= 3 {
        parse_weekend_mask(&evaluate(&args[2], cells)?)?
    } else {
        [false, false, false, false, false, true, true] // default Sat+Sun
    };
    let holidays: std::collections::HashSet<i64> = if args.len() == 4 {
        collect_values(&args[3], cells)?
            .iter()
            .filter_map(|v| to_float(v).ok().map(|f| f as i64))
            .collect()
    } else {
        std::collections::HashSet::new()
    };
    if mask.iter().all(|&weekend| weekend) {
        return Ok(Variant::Integer(0));
    }
    let (lo, hi, sign) = if start <= end {
        (start, end, 1i64)
    } else {
        (end, start, -1)
    };
    if hi.saturating_sub(lo) > MAX_DAY_SPAN {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Integer(
        count_workdays(lo, hi, &mask, &holidays) * sign,
    ))
}

pub(super) fn func_workday_intl(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 || args.len() > 4 {
        return Err("WORKDAY.INTL requires 2 to 4 arguments".into());
    }
    let start = to_float(&evaluate(&args[0], cells)?)? as i64;
    let days = to_float(&evaluate(&args[1], cells)?)? as i64;
    let mask = if args.len() >= 3 {
        parse_weekend_mask(&evaluate(&args[2], cells)?)?
    } else {
        [false, false, false, false, false, true, true]
    };
    if mask.iter().all(|&weekend| weekend) {
        return Ok(Variant::Error(ExcelError::Value));
    }
    let holidays: std::collections::HashSet<i64> = if args.len() == 4 {
        collect_values(&args[3], cells)?
            .iter()
            .filter_map(|v| to_float(v).ok().map(|f| f as i64))
            .collect()
    } else {
        std::collections::HashSet::new()
    };
    if days.saturating_abs() > MAX_DAY_SPAN || start.saturating_abs() > MAX_DAY_SPAN {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let mut current = start;
    let mut remaining = days.abs();
    let step = if days >= 0 { 1i64 } else { -1 };
    while remaining > 0 {
        current += step;
        if !is_weekend_intl(current, &mask) && !holidays.contains(&current) {
            remaining -= 1;
        }
    }
    Ok(Variant::Date(current))
}
