//! VBA value coercion, comparison, dates and binary operators.

use super::*;

/// VBA's `n`/`nn` (minutes) as Excel's `m`/`mm`, outside quoted text.
#[doc(hidden)]
pub fn vba_minutes_as_excel(fmt: &str) -> String {
    let mut out = String::with_capacity(fmt.len());
    let mut quoted = false;
    let mut escaped = false;
    let mut bracketed = false;
    for c in fmt.chars() {
        if escaped {
            out.push(c);
            escaped = false;
            continue;
        }
        match c {
            '"' if !bracketed => quoted = !quoted,
            '[' if !quoted => bracketed = true,
            ']' if !quoted => bracketed = false,
            '\\' if !quoted && !bracketed => escaped = true,
            'n' | 'N' if !quoted && !bracketed => {
                out.push('m');
                continue;
            }
            _ => {}
        }
        out.push(c);
    }
    out
}

#[doc(hidden)]
pub fn format_vba(v: &Variant, fmt: &str, locale: formula::FormulaLocale) -> String {
    let fmt_l = fmt.to_lowercase();
    // Named numeric formats
    if fmt_l == "general number" || fmt_l == "general" || fmt.is_empty() {
        return vba_to_str(v);
    }
    // Dates and times ("yyyy/mm/dd", "hh:nn", "ggge年m月d日(aaa)") and
    // kanji numerals ("[DBNum1]") go through the worksheet number-format
    // engine. VBA writes minutes as `n`; Excel's code is `m`.
    if let Variant::Integer(_) | Variant::Float(_) | Variant::Currency(_) | Variant::Date(_) = v {
        let serial = match v {
            Variant::Integer(n) => *n as f64,
            Variant::Float(f) => *f,
            Variant::Currency(value) => elixcee_types::currency_to_f64(*value),
            Variant::Date(d) => *d as f64,
            _ => 0.0,
        };
        // Named date and time formats (en-US system settings).
        let named = match fmt_l.as_str() {
            "general date" if serial.fract() == 0.0 => Some("m/d/yyyy"),
            "general date" if serial.abs() < 1.0 => Some("h:mm:ss AM/PM"),
            "general date" => Some("m/d/yyyy h:mm:ss AM/PM"),
            "short date" => Some("m/d/yyyy"),
            "medium date" => Some("d-mmm-yy"),
            "long date" => Some("dddd, mmmm d, yyyy"),
            "long time" => Some("h:mm:ss AM/PM"),
            "medium time" => Some("hh:mm AM/PM"),
            "short time" => Some("hh:mm"),
            _ => None,
        };
        if let Some(code) = named {
            return format_vba_date(serial, code);
        }
        // Named number formats (en-US system settings).
        let named = match fmt_l.as_str() {
            "currency" => Some(match locale {
                formula::FormulaLocale::EnUs => "$#,##0.00;($#,##0.00)",
                formula::FormulaLocale::JaJp => "¥#,##0;-¥#,##0",
            }),
            "fixed" => Some("0.00"),
            "standard" => Some("#,##0.00"),
            "percent" => Some("0.00%"),
            "scientific" => Some("0.00E+00"),
            "yes/no" => Some("\"Yes\";\"Yes\";\"No\""),
            "true/false" => Some("\"True\";\"True\";\"False\""),
            "on/off" => Some("\"On\";\"On\";\"Off\""),
            _ => None,
        };
        if let Some(code) = named {
            return crate::formula::numfmt_format_number(serial, code);
        }
        if let Variant::Date(_) = v
            && let Some(code) = with_quarter(serial, fmt)
        {
            return crate::formula::numfmt_format_number(serial, &code);
        }
        let code = vba_minutes_as_excel(fmt);
        let lower = code.to_ascii_lowercase();
        if crate::formula::is_date_format(&code) {
            return format_vba_date(serial, &code);
        }
        if lower.contains("[dbnum") {
            return crate::formula::numfmt_format_number(serial, &code);
        }
    }
    // Numeric patterns ("00000", "¥#,##0", "0.0%", "0;(0)") use the same
    // engine as the worksheet's TEXT.
    let num = match v {
        Variant::Integer(n) => *n as f64,
        Variant::Float(f) => *f,
        Variant::Currency(value) => elixcee_types::currency_to_f64(*value),
        _ => return vba_to_str(v),
    };
    crate::formula::numfmt_format_number(num, &literal_letters(fmt))
}

/// `fmt` with each `q` replaced by the quarter of `serial`, for a format made
/// of literals and `q` only, such as `\Qq`.
fn with_quarter(serial: f64, fmt: &str) -> Option<String> {
    let quarter = (vba_ymd_from_days(serial as i64).1 - 1) / 3 + 1;
    let mut out = String::new();
    let mut found = false;
    let mut chars = fmt.chars();
    while let Some(c) = chars.next() {
        match c {
            '\\' => {
                out.push('\\');
                out.push(chars.next()?);
            }
            'q' | 'Q' => {
                found = true;
                out.push('\\');
                out.push_str(&quarter.to_string());
            }
            c if c.is_ascii_alphanumeric() || c == '"' => return None,
            c => out.push(c),
        }
    }
    found.then_some(out)
}

/// In a VBA numeric format `e` and `g` are ordinary text (except `E+`/`E-`),
/// while the worksheet engine reads them as Japanese era codes.
fn literal_letters(fmt: &str) -> String {
    let mut out = String::with_capacity(fmt.len());
    let mut chars = fmt.chars().peekable();
    let mut quoted = false;
    while let Some(c) = chars.next() {
        match c {
            '"' => quoted = !quoted,
            '\\' if !quoted => {
                out.push(c);
                out.extend(chars.next());
                continue;
            }
            'e' | 'E' if !quoted && matches!(chars.peek(), Some('+' | '-')) => {}
            'e' | 'E' | 'g' | 'G' if !quoted => out.push('\\'),
            _ => {}
        }
        out.push(c);
    }
    out
}

/// Formats a VBA date serial with a worksheet date code. VBA counts from
/// 1899-12-30 while the worksheet engine follows Excel's 1900 calendar, so
/// the two differ by one day before 1900-03-01.
fn format_vba_date(serial: f64, code: &str) -> String {
    if !(0.0..61.0).contains(&serial) {
        return crate::formula::numfmt_format_number(serial, code);
    }
    if serial >= 2.0 {
        return crate::formula::numfmt_format_number(serial - 1.0, code);
    }
    // 1899-12-30 and -31 are outside the engine's calendar; 2017 has the
    // same weekdays, so format that year and write 1899 for it.
    let mut with_year = String::new();
    let mut chars = code.chars().peekable();
    let mut quoted = false;
    while let Some(c) = chars.next() {
        if c == '"' {
            quoted = !quoted;
        }
        if quoted || !matches!(c, 'y' | 'Y') {
            with_year.push(c);
            continue;
        }
        let mut run = 1;
        while chars.next_if(|next| matches!(next, 'y' | 'Y')).is_some() {
            run += 1;
        }
        with_year.push_str(if run > 2 { "\"1899\"" } else { "\"99\"" });
    }
    crate::formula::numfmt_format_number(serial + 43099.0, &with_year)
}

/// `March 2026` or `Mar 2026`, as the serial of the month's first day.
fn month_and_year(text: &str) -> Option<i64> {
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
    let (month, year) = text.split_once(' ')?;
    if year.len() != 4 || !year.bytes().all(|b| b.is_ascii_digit()) {
        return None;
    }
    let month = month.to_ascii_lowercase();
    let index = MONTHS
        .iter()
        .position(|name| *name == month || (month.len() == 3 && name.starts_with(&month)))?;
    Some(vba_days_from_ymd(year.parse().ok()?, index as i64 + 1, 1))
}

/// `"Jan 31, 2027"`.
fn month_day_year(text: &str) -> Option<i64> {
    let (month_day, year) = text.split_once(", ")?;
    let (month, day) = month_day.split_once(' ')?;
    let first = month_and_year(&format!("{month} {year}"))?;
    let (year, month, _) = vba_ymd_from_days(first);
    let day: i64 = day.parse().ok()?;
    (1..=days_in_vba_month(year, month))
        .contains(&day)
        .then(|| first + day - 1)
}

/// `June 15, 2027`, as `IsDate` reads it.
pub(super) fn month_name_date(text: &str) -> bool {
    month_day_year(text).is_some()
}

/// Whether commas in `text` are thousands separators: groups of three digits.
fn grouped_in_threes(text: &str) -> bool {
    let whole = text.split(['.', 'e', 'E']).next().unwrap_or(text);
    whole
        .split(',')
        .skip(1)
        .all(|g| g.trim_end_matches(')').len() == 3)
}

/// What Excel stores when a macro assigns `text` to a cell: it reads the text
/// as if it had been typed, so numbers, booleans and dates convert and a
/// leading apostrophe keeps the rest as text. `today` is the VBA serial used
/// for a month/day without a year.
#[doc(hidden)]
pub fn excel_cell_input(text: &str, _locale: formula::FormulaLocale, today: i64) -> Variant {
    if let Some(rest) = text.strip_prefix('\'') {
        return Variant::Str(rest.into());
    }
    if text.is_empty() {
        return Variant::Empty;
    }
    let trimmed = text.trim();
    if trimmed.eq_ignore_ascii_case("true") {
        return Variant::Boolean(true);
    }
    if trimmed.eq_ignore_ascii_case("false") {
        return Variant::Boolean(false);
    }
    // Typing an error value gives that error.
    if trimmed.starts_with('#')
        && let Ok(error) = trimmed
            .to_ascii_uppercase()
            .parse::<elixcee_types::ExcelError>()
    {
        return Variant::Error(error);
    }
    // "1,23" is not a number: commas group thousands.
    if trimmed.contains(',') && !trimmed.contains(", ") && !grouped_in_threes(trimmed) {
        return Variant::Str(text.into());
    }
    // `12 AM`: an hour alone is a time.
    let upper = trimmed.to_ascii_uppercase();
    if let Some(hour) = upper
        .strip_suffix(" AM")
        .or_else(|| upper.strip_suffix(" PM"))
        && hour.bytes().all(|b| b.is_ascii_digit())
        && let Some(time) =
            parse_vba_time_string(&format!("{hour}:00 {}", &upper[hour.len() + 1..]))
    {
        return Variant::Float(time);
    }
    // "$5" is a Currency amount.
    if let Some(amount) = trimmed.strip_prefix('$')
        && let Some(value) = parse_vba_numeric(amount, formula::FormulaLocale::EnUs)
        && (value * 10_000.0).abs() < i64::MAX as f64
    {
        return Variant::Currency((value * 10_000.0).round() as i64);
    }
    let (number, scale) = match trimmed.strip_suffix('%') {
        Some(number) => (number, 0.01),
        None => (trimmed, 1.0),
    };
    // Excel reads a macro's text the en-US way, whatever its locale: `¥1`
    // and `2026年4月1日` stay text.
    if let Some(value) = parse_vba_numeric(number, formula::FormulaLocale::EnUs) {
        return Variant::Float(value * scale);
    }
    if let Some(serial) = month_and_year(trimmed) {
        return Variant::Date(serial);
    }
    if let Some(serial) = month_day_year(trimmed) {
        return Variant::Date(serial);
    }
    if trimmed.contains(['/', '-', ':']) && !trimmed.contains('年') {
        let mut date = trimmed.to_string();
        let mut parts = trimmed.split(['/', '-']);
        if let (Some(month), Some(day), None) = (parts.next(), parts.next(), parts.next())
            && (1..=2).contains(&month.len())
            && (1..=2).contains(&day.len())
        {
            let year = vba_ymd_from_days(today).0;
            date = format!("{year}/{month}/{day}");
        }
        if let Some(serial) = parse_vba_date_string(&date) {
            // A time alone is a number, midnight included.
            return if serial.fract() == 0.0 && date.contains(['/', '-']) {
                Variant::Date(serial as i64)
            } else {
                Variant::Float(serial)
            };
        }
    }
    Variant::Str(text.into())
}

/// Numeric text accepted by VBA's conversion functions and IsNumeric.
#[doc(hidden)]
pub fn parse_vba_numeric(text: &str, locale: formula::FormulaLocale) -> Option<f64> {
    let trimmed = text.trim();
    if let Ok(value) = trimmed.parse::<f64>() {
        return value.is_finite().then_some(value);
    }
    if let Some(value) = parse_radix_literal(trimmed) {
        return Some(value);
    }
    let value = normalize_vba_numeric(trimmed, locale)?
        .parse::<f64>()
        .ok()?;
    value.is_finite().then_some(value)
}

/// `"&H10"` and `"&O17"` as VBA converts them: up to 16 bits is an Integer
/// and up to 32 bits a Long, so `"&HFFFF"` is -1.
fn parse_radix_literal(text: &str) -> Option<f64> {
    let rest = text.strip_prefix('&')?;
    let radix = match rest.chars().next()? {
        'h' | 'H' => 16,
        'o' | 'O' => 8,
        _ => return None,
    };
    let digits = &rest[1..];
    if !digits.starts_with(|c: char| c.is_digit(radix)) {
        return None;
    }
    let bits = u32::from_str_radix(digits, radix).ok()?;
    Some(match u16::try_from(bits) {
        Ok(short) => f64::from(short as i16),
        Err(_) => f64::from(bits as i32),
    })
}

fn normalize_vba_numeric(trimmed: &str, locale: formula::FormulaLocale) -> Option<String> {
    // Width forms share their ASCII semantics. The Unicode minus sign is
    // separate from the full-width ASCII range.
    let normalized: String = trimmed
        .chars()
        .map(|ch| match ch {
            '！'..='～' => char::from_u32(u32::from(ch) - 0xfee0).expect("ASCII width mapping"),
            '−' => '-',
            '￥' => '¥',
            _ => ch,
        })
        .collect();
    let currency = match locale {
        formula::FormulaLocale::EnUs => '$',
        formula::FormulaLocale::JaJp => '¥',
    };
    let parentheses = normalized
        .strip_prefix('(')
        .and_then(|value| value.strip_suffix(')'));
    let number = parentheses.unwrap_or(&normalized).trim();
    let number = number.strip_prefix(currency).unwrap_or(number).trim_start();
    if parentheses.is_some() && number.starts_with(['+', '-']) {
        return None;
    }
    let fractional = number.find(['.', 'e', 'E']).unwrap_or(number.len());
    let (integer, suffix) = number.split_at(fractional);
    if integer.starts_with(',') || integer.ends_with(',') || suffix.contains(',') {
        return None;
    }
    let sign = if parentheses.is_some() { "-" } else { "" };
    Some(format!("{sign}{}{suffix}", integer.replace(',', "")))
}

#[doc(hidden)]
pub fn coerce_currency(value: &Variant, locale: formula::FormulaLocale) -> Result<Variant, String> {
    use elixcee_types::CURRENCY_SCALE;
    let overflow = || "Overflow".to_string();
    let scaled = match value {
        Variant::Currency(scaled) => *scaled,
        Variant::Integer(value) => value.checked_mul(CURRENCY_SCALE).ok_or_else(overflow)?,
        Variant::Str(text) => {
            let normalized = normalize_vba_numeric(text.trim(), locale)
                .ok_or_else(|| "Type mismatch".to_string())?;
            parse_currency_decimal(&normalized)?
        }
        other => scale_currency_float(to_f64(other)?)?,
    };
    Ok(Variant::Currency(scaled))
}

fn scale_currency_float(value: f64) -> Result<i64, String> {
    let factor = elixcee_types::CURRENCY_SCALE as f64;
    let product = value * factor;
    if !product.is_finite() {
        return Err("Overflow".into());
    }
    let mut scaled = product.round_ties_even();
    // `1.23445 * 10000` rounds to exactly ...4.5 although the double is above
    // it: decide such a tie by what the multiplication lost.
    if (product - product.trunc()).abs() == 0.5 {
        let lost = value.mul_add(factor, -product);
        if lost > 0.0 {
            scaled = product.ceil();
        } else if lost < 0.0 {
            scaled = product.floor();
        }
    }
    if (i64::MIN as f64..-(i64::MIN as f64)).contains(&scaled) {
        Ok(scaled as i64)
    } else {
        Err("Overflow".into())
    }
}

fn parse_currency_decimal(number: &str) -> Result<i64, String> {
    let mismatch = || "Type mismatch".to_string();
    let overflow = || "Overflow".to_string();
    let negative = number.starts_with('-');
    let unsigned = number.strip_prefix(['+', '-']).unwrap_or(number);
    let (mantissa, exponent) = match unsigned.split_once(['e', 'E']) {
        Some((mantissa, exponent)) => (mantissa, exponent.parse::<i64>().map_err(|_| mismatch())?),
        None => (unsigned, 0),
    };
    let (whole, fraction) = mantissa.split_once('.').unwrap_or((mantissa, ""));
    if mantissa.is_empty()
        || whole.len() + fraction.len() == 0
        || !whole
            .bytes()
            .chain(fraction.bytes())
            .all(|digit| digit.is_ascii_digit())
    {
        return Err(mismatch());
    }
    let digits = whole.bytes().chain(fraction.bytes());
    let leading_zeroes = digits.clone().take_while(|digit| *digit == b'0').count();
    if leading_zeroes == whole.len() + fraction.len() {
        return Ok(0);
    }
    let kept = exponent.saturating_add(whole.len() as i64 - leading_zeroes as i64 + 4);
    if kept < 0 {
        return Ok(0);
    }
    if kept > 19 {
        return Err(overflow());
    }
    let mut digits = digits.skip(leading_zeroes);
    let mut scaled = 0_i128;
    for _ in 0..kept {
        scaled = scaled * 10 + i128::from(digits.next().unwrap_or(b'0') - b'0');
    }
    if let Some(next) = digits.next()
        && (next > b'5' || (next == b'5' && (scaled % 2 == 1 || digits.any(|digit| digit != b'0'))))
    {
        scaled += 1;
    }
    i64::try_from(if negative { -scaled } else { scaled }).map_err(|_| overflow())
}

#[doc(hidden)]
pub fn coerce_vba_numeric(value: &Variant, locale: formula::FormulaLocale) -> Result<f64, String> {
    match value {
        Variant::Str(text) => {
            parse_vba_numeric(text, locale).ok_or_else(|| "Type mismatch".to_string())
        }
        _ => to_f64(value),
    }
}

#[doc(hidden)]
pub fn to_f64(v: &Variant) -> Result<f64, String> {
    match v {
        Variant::Integer(n) => Ok(*n as f64),
        Variant::Float(f) => Ok(*f),
        Variant::Currency(scaled) => Ok(elixcee_types::currency_to_f64(*scaled)),
        // VBA represents True as -1 internally (CInt(True) = -1), unlike Excel worksheet
        // formulas where TRUE arithmetic-coerces to 1 -- see formula::eval's separate
        // to_float, which is correct as 1.0 for that different language. Found via the
        // vba-semantics suite's operator-coercion matrix: True + 5 was returning 6 instead
        // of VBA's documented 4.
        Variant::Boolean(b) => Ok(if *b { -1.0 } else { 0.0 }),
        Variant::Date(s) => Ok(*s as f64),
        Variant::Error(e) => Err(e.to_string()),
        Variant::Empty => Ok(0.0),
        // Real VBA error 94. Unlike Empty (documented as 0 in a numeric
        // context), Null has no numeric value at all. Every documented
        // Null-propagating operator short-circuits before reaching here, so
        // this only fires where a Null genuinely can't propagate (e.g. a
        // function argument that must be a number).
        Variant::Null => Err("Invalid use of Null".into()),
        Variant::Str(s) => s
            .parse::<f64>()
            .map_err(|_| format!("Cannot convert '{}' to number", s)),
        Variant::Array(_) | Variant::VbaArray(_) => Err("Cannot convert array to number".into()),
        Variant::Record(_) => Err("Cannot convert record to number".into()),
    }
}

/// Same as to_f64, but for WorksheetFunction.* (eval_wsf/flat_nums) call sites only:
/// Application.WorksheetFunction bridges into Excel's own calculation engine, so its
/// Boolean coercion matches a worksheet formula (TRUE=1), not VBA's own True=-1 --
/// confirmed live (WorksheetFunction.Sum(True, True) is 2 in real VBA, not -2). Found when
/// the True=-1 fix to plain to_f64 silently changed this too, since flat_nums used to share
/// it; every other Variant kind coerces identically either way.
#[doc(hidden)]
pub fn to_f64_excel(v: &Variant) -> Result<f64, String> {
    match v {
        Variant::Boolean(b) => Ok(if *b { 1.0 } else { 0.0 }),
        other => to_f64(other),
    }
}

#[doc(hidden)]
pub fn is_truthy(v: &Variant) -> bool {
    match v {
        Variant::Boolean(b) => *b,
        Variant::Integer(n) => *n != 0,
        Variant::Float(f) => *f != 0.0,
        Variant::Currency(scaled) => *scaled != 0,
        Variant::Str(s) => !s.is_empty(),
        Variant::Date(_) => true,
        Variant::Error(_) => false,
        Variant::Empty => false,
        // Documented on the If...Then...Else statement page: "If condition
        // is Null, condition is treated as False." Not an error — this is
        // the one place VBA gives Null a Boolean reading.
        Variant::Null => false,
        Variant::Array(a) => !a.is_empty(),
        Variant::VbaArray(a) => !a.elements.is_empty(),
        Variant::Record(_) => true,
    }
}

#[doc(hidden)]
pub fn vba_eq_with_compare(a: &Variant, b: &Variant, compare: OptionCompare) -> bool {
    match (a, b) {
        (Variant::Integer(x), Variant::Integer(y)) => x == y,
        (Variant::Float(x), Variant::Float(y)) => x == y,
        (Variant::Currency(x), Variant::Currency(y)) => x == y,
        (Variant::Currency(x), Variant::Integer(y))
        | (Variant::Integer(y), Variant::Currency(x)) => {
            Some(*x) == y.checked_mul(elixcee_types::CURRENCY_SCALE)
        }
        (Variant::Currency(x), Variant::Float(y)) | (Variant::Float(y), Variant::Currency(x)) => {
            // The Double is compared as a Currency: `c = 0.1 + 0.2` holds.
            elixcee_types::currency_to_f64(*x) == (*y * 10_000.0).round_ties_even() / 10_000.0
        }
        (Variant::Integer(x), Variant::Float(y)) => (*x as f64) == *y,
        (Variant::Float(x), Variant::Integer(y)) => *x == (*y as f64),
        (Variant::Date(x), Variant::Date(y)) => x == y,
        (Variant::Date(x), Variant::Integer(y)) => x == y,
        (Variant::Integer(x), Variant::Date(y)) => x == y,
        (Variant::Str(x), Variant::Str(y)) => match compare {
            OptionCompare::Binary => x == y,
            OptionCompare::Legacy | OptionCompare::Text => x.to_uppercase() == y.to_uppercase(),
        },
        (Variant::Boolean(x), Variant::Boolean(y)) => x == y,
        (Variant::Empty, Variant::Empty) => true,
        // Documented VBA comparison rules: Empty numeric-compares as 0, string-compares as
        // "" -- vba_cmp (used for </>) already applies this via to_f64's Empty=>0.0 arm, but
        // vba_eq's old catch-all fell through to `false` for e.g. `0 = Empty`, an internal
        // inconsistency between = and < on the same operand pair. Found via the
        // vba-semantics suite's comparison-coercion matrix.
        (Variant::Empty, Variant::Str(s)) | (Variant::Str(s), Variant::Empty) => s.is_empty(),
        (Variant::Empty, other) | (other, Variant::Empty) => {
            to_f64(other).map(|f| f == 0.0).unwrap_or(false)
        }
        (Variant::Error(_), _) | (_, Variant::Error(_)) => false,
        _ => false,
    }
}

#[doc(hidden)]
pub fn vba_eq(a: &Variant, b: &Variant) -> bool {
    vba_eq_with_compare(a, b, OptionCompare::Legacy)
}

#[doc(hidden)]
pub fn vba_cmp_with_compare(
    a: &Variant,
    b: &Variant,
    compare: OptionCompare,
) -> Result<std::cmp::Ordering, String> {
    // String operands follow the active module's Option Compare mode.
    if let (Variant::Str(sa), Variant::Str(sb)) = (a, b) {
        return Ok(match compare {
            OptionCompare::Binary => sa.cmp(sb),
            OptionCompare::Legacy | OptionCompare::Text => {
                sa.to_uppercase().cmp(&sb.to_uppercase())
            }
        });
    }
    if let (Variant::Currency(a), Variant::Currency(b)) = (a, b) {
        return Ok(a.cmp(b));
    }
    // Mixed string/number: try numeric first, fall back to string coercion.
    match (to_f64(a), to_f64(b)) {
        (Ok(fa), Ok(fb)) => fa
            .partial_cmp(&fb)
            .ok_or_else(|| "Cannot compare NaN values".into()),
        _ => {
            let sa = match a {
                Variant::Str(s) => s.clone(),
                _ => format!("{:?}", a).into(),
            };
            let sb = match b {
                Variant::Str(s) => s.clone(),
                _ => format!("{:?}", b).into(),
            };
            Ok(match compare {
                OptionCompare::Binary => sa.cmp(&sb),
                OptionCompare::Legacy | OptionCompare::Text => {
                    sa.to_uppercase().cmp(&sb.to_uppercase())
                }
            })
        }
    }
}

/// A length argument (`Left`, `Right`, `Mid`, `Space`, `String`): VBA rounds
/// it and rejects a negative value with error 5.
#[doc(hidden)]
pub fn vba_length_arg(v: &Variant) -> Result<usize, String> {
    let f = to_f64(v)?.round_ties_even();
    if f < 0.0 {
        return Err("Invalid procedure call or argument".into());
    }
    Ok(f as usize)
}

/// The count for `Space`/`String`: a Long, and small enough to allocate.
#[doc(hidden)]
pub fn vba_repeat_count(v: &Variant) -> Result<usize, String> {
    let n = vba_length_arg(v)?;
    if n > i32::MAX as usize {
        return Err("Overflow".into());
    }
    if n > 1 << 28 {
        return Err("Out of memory".into());
    }
    Ok(n)
}

/// A 1-based start position (`Mid`, `InStr`, `Replace`): below 1 is error 5.
#[doc(hidden)]
pub fn vba_start_arg(v: &Variant) -> Result<usize, String> {
    let f = to_f64(v)?.round_ties_even();
    if f < 1.0 {
        return Err("Invalid procedure call or argument".into());
    }
    Ok(f as usize)
}

#[doc(hidden)]
pub fn vba_round_arg(v: &Variant) -> Result<i64, String> {
    Ok(to_f64(v)?.round_ties_even() as i64)
}

/// The `compare` argument of InStr/InStrRev/Replace/StrComp.
#[doc(hidden)]
pub fn compare_mode_arg(v: &Variant) -> Result<OptionCompare, String> {
    match vba_round_arg(v)? {
        0 => Ok(OptionCompare::Binary),
        1 | 2 => Ok(OptionCompare::Text),
        -1 => Ok(OptionCompare::Legacy),
        _ => Err("Invalid procedure call or argument".into()),
    }
}

#[doc(hidden)]
pub fn chars_equal(a: &[char], b: &[char], compare: OptionCompare) -> bool {
    a.len() == b.len()
        && match compare {
            OptionCompare::Binary => a == b,
            OptionCompare::Text | OptionCompare::Legacy => a
                .iter()
                .zip(b)
                .all(|(x, y)| x == y || x.to_uppercase().eq(y.to_uppercase())),
        }
}

#[doc(hidden)]
pub fn vba_replace(
    hay: &[char],
    find: &str,
    with: &str,
    count: i64,
    compare: OptionCompare,
    max_bytes: Option<usize>,
) -> String {
    let needle: Vec<char> = find.chars().collect();
    if needle.is_empty() || count == 0 {
        return hay.iter().collect();
    }
    let mut out = String::new();
    let (mut i, mut done) = (0usize, 0i64);
    // Stops one match past `max_bytes`; the caller turns that into an error.
    while i < hay.len() && max_bytes.is_none_or(|max| out.len() <= max) {
        if (count < 0 || done < count)
            && i + needle.len() <= hay.len()
            && chars_equal(&hay[i..i + needle.len()], &needle, compare)
        {
            out.push_str(with);
            i += needle.len();
            done += 1;
        } else {
            out.push(hay[i]);
            i += 1;
        }
    }
    out
}

#[doc(hidden)]
pub fn proper_case(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    let mut at_word_start = true;
    for c in s.chars() {
        if c.is_alphanumeric() {
            if at_word_start {
                out.extend(c.to_uppercase());
            } else {
                out.extend(c.to_lowercase());
            }
            at_word_start = false;
        } else {
            out.push(c);
            at_word_start = true;
        }
    }
    out
}

/// Days since VBA's day 0 (1899-12-30) for a proleptic Gregorian date. Month
/// and day overflow roll over the way DateSerial does (month 13 is January of
/// the next year, day 0 is the last day of the previous month).
#[doc(hidden)]
pub fn vba_days_from_ymd(y: i64, m: i64, d: i64) -> i64 {
    let total = y * 12 + (m - 1);
    let (y, m) = (total.div_euclid(12), total.rem_euclid(12) + 1);
    // Howard Hinnant's days_from_civil, shifted to 1899-12-30
    let y = if m <= 2 { y - 1 } else { y };
    let era = y.div_euclid(400);
    let yoe = y - era * 400;
    let mp = (m + 9) % 12;
    let doy = (153 * mp + 2) / 5;
    let doe = yoe * 365 + yoe / 4 - yoe / 100 + doy;
    let unix = era * 146097 + doe - 719468;
    unix + 25569 + (d - 1)
}

#[doc(hidden)]
pub fn vba_ymd_from_days(days: i64) -> (i64, i64, i64) {
    let z = days - 25569 + 719468;
    let era = z.div_euclid(146097);
    let doe = z - era * 146097;
    let yoe = (doe - doe / 1460 + doe / 36524 - doe / 146096) / 365;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let d = doy - (153 * mp + 2) / 5 + 1;
    let m = if mp < 10 { mp + 3 } else { mp - 9 };
    let y = yoe + era * 400 + if m <= 2 { 1 } else { 0 };
    (y, m, d)
}

#[doc(hidden)]
pub fn days_in_vba_month(y: i64, m: i64) -> i64 {
    vba_days_from_ymd(y, m + 1, 1) - vba_days_from_ymd(y, m, 1)
}

/// VBA's date range is 100-01-01 to 9999-12-31.
#[doc(hidden)]
pub fn vba_date_variant(serial: f64) -> Result<Variant, String> {
    if !(-657434.0..2958466.0).contains(&serial) {
        return Err("Overflow".into());
    }
    Ok(if serial.fract() == 0.0 {
        Variant::Date(serial as i64)
    } else {
        Variant::Float(serial)
    })
}

/// The date serial a date function reads from its argument: a number is used
/// as is, a string must parse as a date or time.
#[doc(hidden)]
pub fn vba_date_value(v: &Variant) -> Result<f64, String> {
    let serial = match v {
        Variant::Str(s) => match s.trim().parse::<f64>() {
            Ok(f) => f,
            Err(_) => parse_vba_date_string(s).ok_or_else(|| "Type mismatch".to_string())?,
        },
        Variant::Null => return Err("Invalid use of Null".into()),
        other => to_f64(other)?,
    };
    // VBA dates run from 100-01-01 to 9999-12-31; anything else overflows
    if !(-657434.0..2958466.0).contains(&serial) {
        return Err("Overflow".into());
    }
    Ok(serial)
}

/// Parses the date and time strings that `CDate`/`IsDate` accept, in
/// locale-independent forms: ISO `yyyy-mm-dd`, `yyyy/mm/dd`, US `m/d/yyyy`,
/// each optionally followed by a time `h:mm[:ss] [AM|PM]`, or a time alone.
#[doc(hidden)]
pub fn parse_vba_date_string(s: &str) -> Option<f64> {
    let s = s.trim();
    // `2026年1月1日` reads as `2026/1/1`.
    if let Some((year, rest)) = s.split_once('年')
        && let Some((month, rest)) = rest.split_once('月')
        && let Some((day, time)) = rest.split_once('日')
    {
        return parse_vba_date_string(&format!("{year}/{month}/{day}{time}"));
    }
    if s.is_empty() {
        return None;
    }
    let (date_part, time_part) = match s.find(' ') {
        Some(i) if s[..i].contains(['-', '/']) => (Some(&s[..i]), Some(s[i + 1..].trim())),
        _ if s.contains(['-', '/']) => (Some(s), None),
        _ => (None, Some(s)),
    };
    let mut serial = 0.0;
    if let Some(d) = date_part {
        let parts: Vec<&str> = d.split(['-', '/']).collect();
        if parts.len() != 3 {
            return None;
        }
        let nums: Vec<i64> = parts
            .iter()
            .map(|p| p.parse().ok())
            .collect::<Option<_>>()?;
        let (y, m, day) = if parts[0].len() == 4 {
            (nums[0], nums[1], nums[2])
        } else if parts[2].len() == 4 || parts[2].len() <= 2 {
            let y = if parts[2].len() <= 2 {
                if nums[2] < 30 {
                    nums[2] + 2000
                } else {
                    nums[2] + 1900
                }
            } else {
                nums[2]
            };
            (y, nums[0], nums[1])
        } else {
            return None;
        };
        if !(1..=12).contains(&m)
            || day < 1
            || day > days_in_vba_month(y, m)
            || !(100..=9999).contains(&y)
        {
            return None;
        }
        serial = vba_days_from_ymd(y, m, day) as f64;
    }
    if let Some(t) = time_part {
        serial += parse_vba_time_string(t)?;
    }
    Some(serial)
}

#[doc(hidden)]
pub fn parse_vba_time_string(t: &str) -> Option<f64> {
    let upper = t.trim().to_uppercase();
    let (clock, pm) = if let Some(c) = upper.strip_suffix("PM") {
        (c.trim(), Some(true))
    } else if let Some(c) = upper.strip_suffix("AM") {
        (c.trim(), Some(false))
    } else {
        (upper.as_str(), None)
    };
    let parts: Vec<&str> = clock.split(':').collect();
    if parts.len() < 2 || parts.len() > 3 {
        return None;
    }
    let nums: Vec<i64> = parts
        .iter()
        .map(|p| p.parse().ok())
        .collect::<Option<_>>()?;
    let mut h = nums[0];
    let (mi, se) = (nums[1], nums.get(2).copied().unwrap_or(0));
    match pm {
        Some(true) if (1..=12).contains(&h) => h = h % 12 + 12,
        Some(false) if (1..=12).contains(&h) => h %= 12,
        Some(_) => return None,
        None => {}
    }
    if !(0..24).contains(&h) || !(0..60).contains(&mi) || !(0..60).contains(&se) {
        return None;
    }
    Some((h * 3600 + mi * 60 + se) as f64 / 86400.0)
}

#[doc(hidden)]
pub fn as_int_if_whole(f: f64) -> Variant {
    if f.fract() == 0.0 && f >= i64::MIN as f64 && f <= i64::MAX as f64 {
        Variant::Integer(f as i64)
    } else {
        Variant::Float(f)
    }
}

/// Parses `Val()`'s leading numeric prefix: optional leading whitespace,
/// optional sign, digits, optional `.digits` — stopping at (not erroring
/// on) the first character that doesn't fit, same as real VBA. Returns 0.0
/// if no valid numeric prefix exists at all. Scoped to this core grammar;
/// real VBA's documented embedded-whitespace-stripping inside the numeric
/// prefix (`Val("1 2 3")` == 123) isn't attempted — no evidence it's
/// needed, and this project doesn't guess at rarely-exercised VBA quirks.
#[doc(hidden)]
pub fn parse_vba_val_prefix(s: &str) -> f64 {
    // Val ignores blanks, tabs and line feeds anywhere in the string.
    let compact: String = s
        .chars()
        .filter(|c| !matches!(c, ' ' | '\t' | '\n' | '\r'))
        .collect();
    let bytes = compact.as_bytes();
    // `&H1F` / `&O17`: a hex or octal prefix, signed like an Integer or Long.
    if bytes.len() > 2 && bytes[0] == b'&' {
        let radix = match bytes[1].to_ascii_uppercase() {
            b'H' => 16,
            b'O' => 8,
            _ => return 0.0,
        };
        let digits: String = compact[2..]
            .chars()
            .take_while(|c| c.is_digit(radix))
            .collect();
        let Ok(value) = u64::from_str_radix(&digits, radix) else {
            return 0.0;
        };
        return if value <= 0xFFFF && digits.len() <= if radix == 16 { 4 } else { 6 } {
            f64::from(value as u16 as i16)
        } else {
            f64::from(value as u32 as i32)
        };
    }
    let mut i = 0;
    if i < bytes.len() && (bytes[i] == b'+' || bytes[i] == b'-') {
        i += 1;
    }
    let mut end = i;
    let mut seen_digit = false;
    while i < bytes.len() && bytes[i].is_ascii_digit() {
        i += 1;
        seen_digit = true;
        end = i;
    }
    if i < bytes.len() && bytes[i] == b'.' {
        let after_dot = i + 1;
        let mut j = after_dot;
        while j < bytes.len() && bytes[j].is_ascii_digit() {
            j += 1;
        }
        if j > after_dot {
            end = j;
            seen_digit = true;
        }
        i = j;
    }
    if !seen_digit {
        return 0.0;
    }
    let mut text = compact[..end].to_string();
    // An exponent (`1e2`, `1D2`) counts when digits follow it.
    if i == end && i < bytes.len() && matches!(bytes[i], b'e' | b'E' | b'd' | b'D') {
        let mut j = i + 1;
        if j < bytes.len() && (bytes[j] == b'+' || bytes[j] == b'-') {
            j += 1;
        }
        let digits_start = j;
        while j < bytes.len() && bytes[j].is_ascii_digit() {
            j += 1;
        }
        if j > digits_start {
            text.push('e');
            text.push_str(&compact[i + 1..j]);
        }
    }
    text.parse::<f64>().unwrap_or(0.0)
}

/// Whole days since the Unix epoch, for `Date`/`Now` — same
/// `unix_days + 25569` (Excel serial of 1970-01-01) convention the formula
/// engine's own `func_now` uses.
#[doc(hidden)]
pub fn unix_epoch_days() -> u64 {
    std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .unwrap_or_default()
        .as_secs()
        / 86400
}

/// Seconds elapsed since local midnight UTC, for `Time`/`Now`'s fractional
/// time-of-day component.
#[doc(hidden)]
pub fn unix_seconds_of_day() -> u64 {
    std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .unwrap_or_default()
        .as_secs()
        % 86400
}

#[doc(hidden)]
pub fn to_cell_index(v: Variant, label: &str) -> Result<u32, String> {
    // `Cells(1, "C")`
    if label == "col"
        && let Variant::Str(letters) = &v
        && (1..=3).contains(&letters.len())
        && letters.bytes().all(|b| b.is_ascii_alphabetic())
    {
        return Ok(letters.bytes().fold(0, |n, b| {
            n * 26 + u32::from(b.to_ascii_uppercase() - b'A' + 1)
        }));
    }
    let f = to_f64(&v)?;
    if f < 1.0 || f.fract() != 0.0 {
        return Err(format!(
            "Cell {} must be a positive integer, got {}",
            label, f
        ));
    }
    Ok(f as u32)
}

/// VBA's `\`/`Mod` operators round each operand to a whole number first
/// (real VBA coerces to Long via the same round-half-to-even — "banker's
/// rounding" — that `CLng`/`Round` use, not truncation and not Rust's
/// default round-half-away-from-zero `f64::round()`) before doing integer
/// division/modulus. E.g. `5 \ 0.5`: 0.5 rounds to 0 (nearest even), giving
/// `5 \ 0` — a division-by-zero error, not `5 \ 1`.
#[doc(hidden)]
pub fn to_i64_rounded(v: &Variant) -> Result<i64, String> {
    Ok(to_f64(v)?.round_ties_even() as i64)
}

/// `And`/`Or`/`Xor`/(unary) `Not`'s numeric-context coercion: same
/// round-to-Long as `to_i64_rounded`, except a `Boolean` converts to VBA's
/// actual internal bit pattern (`True` = -1 i.e. all-ones, `False` = 0),
/// not `to_f64`'s `1.0`/`0.0` — needed so a mixed `<number> And <boolean>`
/// bitwise-ANDs against the Boolean's real all-ones/all-zeros pattern (e.g.
/// `5 And True` = 5, not 1).
#[doc(hidden)]
pub fn to_i64_bitwise(v: &Variant) -> Result<i64, String> {
    match v {
        Variant::Boolean(b) => Ok(if *b { -1 } else { 0 }),
        other => to_i64_rounded(other),
    }
}

/// Applies every documented Null rule for `op` before the ordinary
/// coercion path ever sees the operands, returning `Some(result)` when Null
/// decides the answer. All sourced from Microsoft's own VBA language
/// reference, fetched live rather than recalled:
///
/// - `+`/`-` (and the rest of arithmetic): "If one or both expressions are
///   Null expressions, result is Null."
/// - `&`: "If both expressions are Null, result is Null. However, if only
///   one expression is Null, that expression is treated as a zero-length
///   string." — the one operator where a single Null does *not* propagate.
/// - comparison operators: each of `<`, `<=`, `>`, `>=`, `=`, `<>` lists
///   "Null if expression1 or expression2 = Null" as a third outcome
///   alongside True/False.
/// - `And`/`Or`/`Xor`/`Not`: three-valued truth tables in which Null does
///   *not* uniformly propagate — `False And Null` is False and
///   `True Or Null` is True, because those two answers are already
///   determined without knowing the missing operand.
///
/// Returning `Option` rather than short-circuiting inside `eval_binop`'s own
/// arms keeps each rule stated once, next to its citation, instead of spread
/// across seven operator branches.
#[doc(hidden)]
pub fn null_rule(op: &VbaBinOp, l: &Variant, r: &Variant) -> Option<Variant> {
    let l_null = matches!(l, Variant::Null);
    let r_null = matches!(r, Variant::Null);
    if !l_null && !r_null {
        return None;
    }
    match op {
        VbaBinOp::Add
        | VbaBinOp::Sub
        | VbaBinOp::Mul
        | VbaBinOp::Div
        | VbaBinOp::Pow
        | VbaBinOp::IntDiv
        | VbaBinOp::Mod
        | VbaBinOp::Eq
        | VbaBinOp::Ne
        | VbaBinOp::Lt
        | VbaBinOp::Le
        | VbaBinOp::Gt
        | VbaBinOp::Ge
        | VbaBinOp::Like => Some(Variant::Null),
        // Only both-Null concatenates to Null; a single Null is "".
        VbaBinOp::Concat => {
            if l_null && r_null {
                Some(Variant::Null)
            } else {
                None
            }
        }
        // `False And Null` -> False; `Null And False` -> False; everything
        // else involving Null -> Null.
        VbaBinOp::And => {
            if matches!(l, Variant::Boolean(false)) || matches!(r, Variant::Boolean(false)) {
                Some(Variant::Boolean(false))
            } else {
                Some(Variant::Null)
            }
        }
        // `True Or Null` -> True; `Null Or True` -> True; everything else
        // involving Null -> Null.
        VbaBinOp::Or => {
            if matches!(l, Variant::Boolean(true)) || matches!(r, Variant::Boolean(true)) {
                Some(Variant::Boolean(true))
            } else {
                Some(Variant::Null)
            }
        }
        // "However, if either expression is Null, result is also Null."
        VbaBinOp::Xor => Some(Variant::Null),
    }
}

/// `to_f64` for an *arithmetic operator's* operand: a string that can't
/// convert to a number gets real VBA's own wording for that situation
/// ("One expression is a numeric data type and the other is a String |
/// A `Type mismatch` error occurs" — the + operator reference), instead of
/// `to_f64`'s internal coercion-failure text.
///
/// Deliberately a wrapper rather than a change to `to_f64` itself: that
/// helper has ~54 call sites across the VM (loop bounds, array indices,
/// function arguments, …), each with its own correct real-VBA wording for
/// its own failure, and only the arithmetic operators are documented to say
/// "Type mismatch" here. Every other `to_f64` message is untouched.
#[doc(hidden)]
pub fn arith_to_f64(v: &Variant) -> Result<f64, String> {
    match v {
        Variant::Str(s) if s.parse::<f64>().is_err() => Err("Type mismatch".into()),
        other => to_f64(other),
    }
}

/// The value of an integer or floating-point operand.
fn plain_number(v: &Variant) -> Option<f64> {
    match v {
        Variant::Integer(n) => Some(*n as f64),
        Variant::Float(f) => Some(*f),
        _ => None,
    }
}

fn currency_arithmetic(
    op: &VbaBinOp,
    left: &Variant,
    right: &Variant,
) -> Option<Result<Variant, String>> {
    let scale = i128::from(elixcee_types::CURRENCY_SCALE);
    let scaled = |value: &Variant| match value {
        Variant::Currency(value) => Some(i128::from(*value)),
        Variant::Integer(value) => Some(i128::from(*value) * scale),
        Variant::Boolean(value) => Some(if *value { -scale } else { 0 }),
        Variant::Empty => Some(0),
        _ => None,
    };
    let (a, b) = (scaled(left)?, scaled(right)?);
    Some(
        currency_scaled_op(op, a, b)?
            .map(Variant::Currency)
            .ok_or_else(|| "Overflow".to_string()),
    )
}

/// `a op b` for two amounts in ten-thousandths, or `None` for an operator
/// Currency has no exact form of. The inner `None` is Overflow.
fn currency_scaled_op(op: &VbaBinOp, a: i128, b: i128) -> Option<Option<i64>> {
    let scale = i128::from(elixcee_types::CURRENCY_SCALE);
    let result = match op {
        VbaBinOp::Add => a + b,
        VbaBinOp::Sub => a - b,
        VbaBinOp::Mul => {
            let Some(product) = a.checked_mul(b) else {
                return Some(None);
            };
            let whole = product / scale;
            let remainder = (product % scale).abs();
            if 2 * remainder > scale || (2 * remainder == scale && whole % 2 != 0) {
                whole + product.signum()
            } else {
                whole
            }
        }
        _ => return None,
    };
    Some(i64::try_from(result).ok())
}

#[doc(hidden)]
pub fn eval_binop_with_compare(
    op: &VbaBinOp,
    l: Variant,
    r: Variant,
    compare: OptionCompare,
) -> Result<Variant, String> {
    // Plain numbers, the common case in loops.
    if let (Some(a), Some(b)) = (plain_number(&l), plain_number(&r)) {
        match op {
            VbaBinOp::Add => return Ok(as_int_if_whole(a + b)),
            VbaBinOp::Sub => return Ok(as_int_if_whole(a - b)),
            VbaBinOp::Mul => return Ok(as_int_if_whole(a * b)),
            _ => {}
        }
    }
    if let Some(v) = null_rule(op, &l, &r) {
        return Ok(v);
    }
    let has_currency = matches!(l, Variant::Currency(_)) || matches!(r, Variant::Currency(_));
    if has_currency && let Some(result) = currency_arithmetic(op, &l, &r) {
        return result;
    }
    match op {
        VbaBinOp::Add | VbaBinOp::Sub | VbaBinOp::Mul | VbaBinOp::Div | VbaBinOp::Pow => {
            // `+` on two strings concatenates in VBA ("34" + "6" is "346")
            if let (VbaBinOp::Add, Variant::Str(a), Variant::Str(b)) = (op, &l, &r) {
                return Ok(Variant::Str(format!("{a}{b}").into()));
            }
            let lf = arith_to_f64(&l)?;
            let rf = arith_to_f64(&r)?;
            let result = match op {
                VbaBinOp::Add => lf + rf,
                VbaBinOp::Sub => lf - rf,
                VbaBinOp::Mul => lf * rf,
                VbaBinOp::Div => {
                    if rf == 0.0 {
                        // VBA reports 0 / 0 as Overflow (error 6), not error 11
                        return Err(if lf == 0.0 {
                            "Overflow"
                        } else {
                            "Division by zero"
                        }
                        .into());
                    }
                    lf / rf
                }
                VbaBinOp::Pow => lf.powf(rf),
                _ => unreachable!(),
            };
            if has_currency {
                if matches!(op, VbaBinOp::Add | VbaBinOp::Sub | VbaBinOp::Mul) {
                    return scale_currency_float(result).map(Variant::Currency);
                }
                return Ok(Variant::Float(result));
            }
            Ok(as_int_if_whole(result))
        }
        VbaBinOp::IntDiv | VbaBinOp::Mod => {
            let li = to_i64_rounded(&l)?;
            let ri = to_i64_rounded(&r)?;
            let result = match op {
                VbaBinOp::IntDiv => li.checked_div(ri),
                VbaBinOp::Mod => li.checked_rem(ri),
                _ => unreachable!(),
            };
            match result {
                Some(v) => Ok(Variant::Integer(v)),
                None if ri == 0 => Err("Division by zero".into()),
                None => Err("Integer division overflow".into()),
            }
        }
        VbaBinOp::And | VbaBinOp::Or | VbaBinOp::Xor => {
            // Both operands genuinely Boolean → logical op, Boolean result
            // (VBA's own distinction between the "logical" and "bitwise"
            // reading of the same operator). Otherwise, numeric bitwise op.
            if let (Variant::Boolean(lb), Variant::Boolean(rb)) = (&l, &r) {
                let result = match op {
                    VbaBinOp::And => *lb && *rb,
                    VbaBinOp::Or => *lb || *rb,
                    VbaBinOp::Xor => *lb != *rb,
                    _ => unreachable!(),
                };
                Ok(Variant::Boolean(result))
            } else {
                let li = to_i64_bitwise(&l)?;
                let ri = to_i64_bitwise(&r)?;
                let result = match op {
                    VbaBinOp::And => li & ri,
                    VbaBinOp::Or => li | ri,
                    VbaBinOp::Xor => li ^ ri,
                    _ => unreachable!(),
                };
                Ok(Variant::Integer(result))
            }
        }
        VbaBinOp::Concat => {
            // A single Null operand is documented to concatenate as a
            // zero-length string, exactly like Empty (the both-Null case
            // already returned Null in `null_rule`).
            let l = if matches!(l, Variant::Null) {
                Variant::Empty
            } else {
                l
            };
            let r = if matches!(r, Variant::Null) {
                Variant::Empty
            } else {
                r
            };
            Ok(Variant::Str(format!("{}{}", l, r).into()))
        }
        VbaBinOp::Eq => Ok(Variant::Boolean(vba_eq_with_compare(&l, &r, compare))),
        VbaBinOp::Ne => Ok(Variant::Boolean(!vba_eq_with_compare(&l, &r, compare))),
        VbaBinOp::Lt => Ok(Variant::Boolean(
            vba_cmp_with_compare(&l, &r, compare)? == std::cmp::Ordering::Less,
        )),
        VbaBinOp::Le => Ok(Variant::Boolean(
            vba_cmp_with_compare(&l, &r, compare)? != std::cmp::Ordering::Greater,
        )),
        VbaBinOp::Gt => Ok(Variant::Boolean(
            vba_cmp_with_compare(&l, &r, compare)? == std::cmp::Ordering::Greater,
        )),
        VbaBinOp::Ge => Ok(Variant::Boolean(
            vba_cmp_with_compare(&l, &r, compare)? != std::cmp::Ordering::Less,
        )),
        VbaBinOp::Like => {
            let text: Vec<char> = vba_to_str(&l).chars().collect();
            let pattern: Vec<char> = vba_to_str(&r).chars().collect();
            Ok(Variant::Boolean(vba_like(&text, &pattern, compare)?))
        }
    }
}

/// VBA's `Like`: `?` one character, `*` any run, `#` one digit, `[abc]`,
/// `[a-z]` and `[!abc]` character lists. Text compare ignores case.
#[doc(hidden)]
pub fn vba_like(text: &[char], pattern: &[char], compare: OptionCompare) -> Result<bool, String> {
    let fold = |c: char| -> char {
        match compare {
            OptionCompare::Binary => c,
            _ => c.to_uppercase().next().unwrap_or(c),
        }
    };
    // parse the pattern into items once
    enum Item {
        Any,
        Run,
        Digit,
        Lit(char),
        Set(bool, Vec<(char, char)>),
    }
    let mut items = Vec::new();
    let mut i = 0;
    while i < pattern.len() {
        match pattern[i] {
            '?' => items.push(Item::Any),
            '*' => items.push(Item::Run),
            '#' => items.push(Item::Digit),
            '[' => {
                let close = pattern[i + 1..]
                    .iter()
                    .position(|&c| c == ']')
                    .map(|p| p + i + 1)
                    .ok_or("Invalid pattern string")?;
                let mut body = &pattern[i + 1..close];
                let negate = body.first() == Some(&'!');
                if negate {
                    body = &body[1..];
                }
                let mut ranges = Vec::new();
                let mut j = 0;
                while j < body.len() {
                    if j + 2 < body.len() && body[j + 1] == '-' {
                        ranges.push((fold(body[j]), fold(body[j + 2])));
                        j += 3;
                    } else {
                        ranges.push((fold(body[j]), fold(body[j])));
                        j += 1;
                    }
                }
                items.push(Item::Set(negate, ranges));
                i = close;
            }
            c => items.push(Item::Lit(fold(c))),
        }
        i += 1;
    }
    let text: Vec<char> = text.iter().map(|&c| fold(c)).collect();
    // dp[j] = pattern prefix of length j matches the text prefix seen so far
    let mut dp = vec![false; items.len() + 1];
    dp[0] = true;
    for j in 0..items.len() {
        if matches!(items[j], Item::Run) && dp[j] {
            dp[j + 1] = true;
        }
    }
    for &c in &text {
        let mut next = vec![false; items.len() + 1];
        for j in 0..items.len() {
            let hit = match &items[j] {
                Item::Run => dp[j] || dp[j + 1] || next[j],
                _ if !dp[j] => false,
                Item::Any => true,
                Item::Digit => c.is_ascii_digit(),
                Item::Lit(l) => *l == c,
                Item::Set(negate, ranges) => {
                    ranges.iter().any(|&(a, b)| a <= c && c <= b) != *negate
                }
            };
            if matches!(items[j], Item::Run) {
                next[j + 1] = dp[j + 1] || next[j];
            } else {
                next[j + 1] = hit;
            }
        }
        dp = next;
    }
    Ok(dp[items.len()])
}

// ── Tests ─────────────────────────────────────────────────────────────────────

/// Encodes a table or column name as letters only, without collisions, for
/// the stand-in names of structured references: ASCII letters other than `q`
/// stay (lower-cased); every other character, `q` included, becomes `q` and
/// six letters `a`-`p` spelling its code point in hex. Names that differ only
/// in digits (`Table1`, `Table2`), in non-ASCII text (`売上`, `費用`) or in where
/// the table name ends and the column name starts can't share a stand-in; the
/// separator `qz` never occurs inside an encoded part.
#[doc(hidden)]
pub fn structured_token_part(name: &str) -> String {
    let mut out = String::with_capacity(name.len());
    for ch in name.chars() {
        if ch.is_ascii_alphabetic() && !ch.eq_ignore_ascii_case(&'q') {
            out.push(ch.to_ascii_lowercase());
        } else {
            out.push('q');
            let code = ch as u32;
            for shift in (0..6).rev() {
                out.push((b'a' + ((code >> (shift * 4)) & 0xf) as u8) as char);
            }
        }
    }
    out
}

#[doc(hidden)]
pub fn vba_to_str(v: &Variant) -> String {
    match v {
        Variant::Str(s) => s.clone().into(),
        Variant::Integer(n) => n.to_string(),
        Variant::Float(f) => vba_float_string(*f),
        Variant::Currency(_) => v.to_string(),
        Variant::Boolean(b) => {
            if *b {
                "True".into()
            } else {
                "False".into()
            }
        }
        Variant::Date(s) => serial_to_display(*s),
        Variant::Error(e) => e.as_str().to_string(),
        // "Any expression that is Empty is also treated as a zero-length
        // string"; a lone Null concatenates the same way (the both-Null
        // case is decided earlier, in `null_rule`).
        Variant::Empty | Variant::Null => String::new(),
        Variant::Array(a) => a.iter().map(vba_to_str).collect::<Vec<_>>().join(", "),
        Variant::VbaArray(a) => a
            .elements
            .iter()
            .map(vba_to_str)
            .collect::<Vec<_>>()
            .join(", "),
        Variant::Record(_) => "[Record]".into(),
    }
}

/// A Double as VBA writes it: at most 15 significant digits, and an exponent
/// (`1E+20`, `1E-05`) outside the range those digits can show.
#[doc(hidden)]
pub fn vba_float_string(f: f64) -> String {
    if f == 0.0 || !f.is_finite() {
        return if f == 0.0 { "0".into() } else { f.to_string() };
    }
    let scientific = format!("{f:.14e}");
    let (mantissa, exponent) = scientific.split_once('e').unwrap_or((&scientific, "0"));
    let exponent: i32 = exponent.parse().unwrap_or(0);
    let trim = |s: &str| {
        if s.contains('.') {
            s.trim_end_matches('0').trim_end_matches('.').to_string()
        } else {
            s.to_string()
        }
    };
    if !(-5..15).contains(&exponent) {
        let sign = if exponent < 0 { '-' } else { '+' };
        format!("{}E{sign}{:02}", trim(mantissa), exponent.abs())
    } else {
        let decimals = (14 - exponent).max(0) as usize;
        trim(&format!("{f:.decimals$}"))
    }
}

#[doc(hidden)]
pub fn flat_nums(vals: &[Variant]) -> Vec<f64> {
    let mut out = vec![];
    for v in vals {
        match v {
            Variant::Array(a) => out.extend(a.iter().filter_map(|x| to_f64_excel(x).ok())),
            Variant::VbaArray(a) => {
                out.extend(a.elements.iter().filter_map(|x| to_f64_excel(x).ok()))
            }
            _ => {
                if let Ok(f) = to_f64_excel(v) {
                    out.push(f);
                }
            }
        }
    }
    out
}

/// [`flat_all`] without copying the values.
#[doc(hidden)]
pub fn flat_iter(vals: &[Variant]) -> impl Iterator<Item = &Variant> {
    vals.iter().flat_map(|v| match v {
        Variant::Array(a) => a.as_slice(),
        Variant::VbaArray(a) => a.elements.as_slice(),
        other => std::slice::from_ref(other),
    })
}

#[doc(hidden)]
pub fn flat_all(vals: &[Variant]) -> Vec<Variant> {
    vals.iter()
        .flat_map(|v| match v {
            Variant::Array(a) => a.clone(),
            Variant::VbaArray(a) => a.elements.clone().into(),
            other => vec![other.clone()].into(),
        })
        .collect()
}

#[cfg(test)]
mod cell_input_tests {
    use super::*;

    #[test]
    fn text_typed_into_a_cell_is_converted() {
        let locale = formula::FormulaLocale::default();
        let today = 45000; // 2023-03-15
        let input = |text| excel_cell_input(text, locale, today);
        assert!(matches!(input("'12"), Variant::Str(s) if &*s == "12"));
        assert!(matches!(input(" TRUE "), Variant::Boolean(true)));
        assert!(matches!(input("false"), Variant::Boolean(false)));
        assert!(matches!(input("50%"), Variant::Float(n) if n == 0.5));
        assert!(matches!(input("12"), Variant::Float(n) if n == 12.0));
        assert!(matches!(input("2024/1/2"), Variant::Date(45293)));
        assert!(matches!(input("3/15"), Variant::Date(45000)));
        assert!(matches!(input("2024-01-02 12:00"), Variant::Float(_)));
        assert!(matches!(input("a-b"), Variant::Str(s) if &*s == "a-b"));
        assert!(matches!(input("hello"), Variant::Str(_)));
    }
}

/// Proofs for Kani (`cargo kani -p elixcee-vba`); see `formal/README.md`.
#[cfg(kani)]
mod proofs {
    use super::*;

    /// Currency `+` and `-` are exact, and fail exactly when the result does
    /// not fit a Currency.
    #[kani::proof]
    fn currency_add_sub_are_exact_or_overflow() {
        let (a, b): (i64, i64) = (kani::any(), kani::any());
        let (a, b) = (i128::from(a), i128::from(b));
        let (op, exact) = if kani::any() {
            (VbaBinOp::Add, a + b)
        } else {
            (VbaBinOp::Sub, a - b)
        };
        let result = currency_scaled_op(&op, a, b).expect("exact operator");
        assert!(result == i64::try_from(exact).ok());
    }

    /// Currency `*` rounds the exact product to four places, ties to even.
    #[kani::proof]
    fn currency_mul_rounds_ties_to_even() {
        // Factors up to +-32767 ten-thousandths, which include every tie.
        let (a, b) = (
            i128::from(kani::any::<i16>()),
            i128::from(kani::any::<i16>()),
        );
        let scale = i128::from(elixcee_types::CURRENCY_SCALE);
        let result = currency_scaled_op(&VbaBinOp::Mul, a, b).expect("exact operator");
        let result = i128::from(result.expect("fits"));
        let off = (result * scale - a * b).abs() * 2;
        assert!(off <= scale);
        if off == scale {
            assert!(result % 2 == 0);
        }
    }

    /// Converting a Double to Currency never panics or wraps.
    #[kani::proof]
    #[kani::unwind(12)]
    fn double_to_currency_is_total() {
        let value: f64 = kani::any();
        if let Ok(scaled) = scale_currency_float(value) {
            assert!(value.is_finite());
            assert!((scaled as f64 - value * 10_000.0).abs() <= 1.0);
        }
    }
}
