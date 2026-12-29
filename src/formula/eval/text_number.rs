//! Text that Excel converts to a number in arithmetic and in `VALUE`:
//! `"50%"`, `"1,000"`, `"$5"`, `"(5)"`, `"1 1/2"`, dates and times.

use super::*;

const MONTHS: [&str; 12] = [
    "january",
    "february",
    "march",
    "april",
    "may",
    "june",
    "july",
    "august",
    "september",
    "october",
    "november",
    "december",
];

pub(super) fn month_number(name: &str) -> Option<u32> {
    let name = name.to_ascii_lowercase();
    let at = MONTHS
        .iter()
        .position(|m| name == *m || (name.len() == 3 && m.starts_with(&name)))?;
    Some(at as u32 + 1)
}

pub(crate) fn text_to_number(text: &str) -> Option<f64> {
    let normalized = crate::formula::cjk::normalize_fullwidth_number(text);
    let s = normalized.as_deref().unwrap_or(text).trim();
    if s.is_empty() {
        return None;
    }
    plain_number(s)
        .or_else(|| fraction(s))
        .or_else(|| date_time(s))
}

fn plain_number(s: &str) -> Option<f64> {
    let (mut s, mut sign) = (s, 1.0);
    if let Some(inner) = s.strip_prefix('(').and_then(|s| s.strip_suffix(')')) {
        (s, sign) = (inner.trim(), -1.0);
    }
    let mut scale = 1.0;
    while let Some(rest) = s.strip_suffix('%') {
        s = rest.trim_end();
        scale /= 100.0;
    }
    if let Some(rest) = s.strip_prefix(['-', '+']) {
        if s.starts_with('-') {
            sign = -sign;
        }
        s = rest.trim_start();
    }
    if let Some(rest) = s.strip_prefix(['$', '¥', '￥']) {
        // `$-3`: the sign may also follow the currency symbol.
        s = match rest.strip_prefix('-') {
            Some(rest) => {
                sign = -sign;
                rest
            }
            None => rest,
        };
    }
    if !s.starts_with(|c: char| c.is_ascii_digit() || c == '.') {
        return None;
    }
    let value = if s.contains(',') {
        let mantissa_end = s.find(['.', 'e', 'E']).unwrap_or(s.len());
        let (whole, rest) = s.split_at(mantissa_end);
        let mut groups = whole.split(',');
        let first = groups.next()?;
        if first.is_empty() || first.len() > 3 || !groups.all(|g| g.len() == 3) {
            return None;
        }
        format!("{}{rest}", whole.replace(',', ""))
            .parse::<f64>()
            .ok()?
    } else {
        s.parse::<f64>().ok()?
    };
    value.is_finite().then_some(sign * value * scale)
}

/// `1 1/2`: a whole number, a space and a fraction.
fn fraction(s: &str) -> Option<f64> {
    let (whole, rest) = s.split_once(' ')?;
    let (num, den) = rest.trim().split_once('/')?;
    let digits = |t: &str| {
        (!t.is_empty() && t.bytes().all(|b| b.is_ascii_digit()))
            .then(|| t.parse::<f64>().ok())
            .flatten()
    };
    let (sign, whole) = match whole.strip_prefix('-') {
        Some(w) => (-1.0, w),
        None => (1.0, whole),
    };
    let den = digits(den)?;
    (den != 0.0).then_some(sign * (digits(whole)? + digits(num)? / den))
}

/// A date, a time, or both, as a serial number.
fn date_time(s: &str) -> Option<f64> {
    if let Some(time) = clock(s) {
        return Some(time);
    }
    if let Some(day) = date(s) {
        return Some(day);
    }
    // A date followed by a time, separated by a space or `T`.
    let split = s
        .match_indices([' ', 'T'])
        .find(|&(i, _)| date(&s[..i]).is_some())?
        .0;
    Some(date(&s[..split])? + clock(s[split + 1..].trim())?.fract())
}

pub(super) fn clock(s: &str) -> Option<f64> {
    let lower = s.to_ascii_lowercase();
    let (body, pm) = if let Some(body) = lower.strip_suffix("am") {
        (body.trim(), Some(false))
    } else if let Some(body) = lower.strip_suffix("pm") {
        (body.trim(), Some(true))
    } else {
        (lower.as_str(), None)
    };
    let mut parts = body.split(':');
    let hour: u32 = parts.next()?.trim().parse().ok()?;
    let minute: u32 = match parts.next() {
        Some(part) => part.trim().parse().ok()?,
        // `5 PM` needs no minutes, but a bare number is not a time.
        None if pm.is_some() => 0,
        None => return None,
    };
    let second: f64 = match parts.next() {
        Some(part) => part.trim().parse().ok()?,
        None => 0.0,
    };
    if parts.next().is_some() || minute >= 60 || !(0.0..60.0).contains(&second) || hour >= 10_000 {
        return None;
    }
    let hour = match pm {
        Some(is_pm) if (1..=12).contains(&hour) => hour % 12 + if is_pm { 12 } else { 0 },
        Some(_) => return None,
        None => hour,
    };
    Some((f64::from(hour) * 3600.0 + f64::from(minute) * 60.0 + second) / 86400.0)
}

/// `2020-01-02`, `2020/1/2`, `1-Jan-2020`, `January 5, 2020`, `Jan 2020`.
pub(super) fn date(s: &str) -> Option<f64> {
    let parts: Vec<&str> = s
        .split(|c: char| matches!(c, '/' | '-' | ',' | '.') || c.is_ascii_whitespace())
        .filter(|p| !p.is_empty())
        .collect();
    let number = |t: &str| {
        t.bytes()
            .all(|b| b.is_ascii_digit())
            .then(|| t.parse::<u32>().ok())
            .flatten()
    };
    // A date typed without its year is in the current year.
    let this_year = || serial_to_ymd(super::reference::today_serial()).0 as u32;
    let (year, month, day) = match parts.as_slice() {
        [m, d] if month_number(m).is_some() && d.len() <= 2 => {
            (this_year(), month_number(m)?, number(d)?)
        }
        [d, m] if month_number(m).is_some() && d.len() <= 2 => {
            (this_year(), month_number(m)?, number(d)?)
        }
        [m, d] if s.contains('/') && m.len() <= 2 && d.len() <= 2 => {
            (this_year(), number(m)?, number(d)?)
        }
        [y, m, d] if y.len() == 4 && number(y).is_some() => (
            number(y)?,
            number(m).or_else(|| month_number(m))?,
            number(d)?,
        ),
        [a, b, y] if month_number(a).is_some() => (number(y)?, month_number(a)?, number(b)?),
        [d, m, y] if month_number(m).is_some() => (number(y)?, month_number(m)?, number(d)?),
        [m, y] if month_number(m).is_some() && y.len() == 4 => (number(y)?, month_number(m)?, 1),
        _ => return None,
    };
    if !(1900..=9999).contains(&year) || !(1..=12).contains(&month) {
        return None;
    }
    if day == 0 || day > days_in_month(year as i32, month) {
        return None;
    }
    Some(date_to_serial(year as i32, month, day) as f64)
}
