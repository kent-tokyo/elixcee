//! String functions.

use super::*;

// ── String functions ──────────────────────────────────────────────────────────

pub(super) fn func_upper(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("UPPER requires 1 argument".into());
    }
    Ok(match evaluate(&args[0], cells)? {
        error @ Variant::Error(_) => error,
        value => Variant::Str(crate::formula::cjk::excel_upper(&to_str(&value)).into()),
    })
}

pub(super) fn func_lower(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("LOWER requires 1 argument".into());
    }
    Ok(match evaluate(&args[0], cells)? {
        error @ Variant::Error(_) => error,
        value => Variant::Str(crate::formula::cjk::excel_lower(&to_str(&value)).into()),
    })
}

pub(super) fn func_phonetic(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("PHONETIC requires 1 argument".into());
    }
    // OOXML phonetic runs are not currently retained by the workbook model.
    // Preserve the source text rather than invoking any locale-dependent UI or
    // speech service; this is deterministic and safe for headless execution.
    match evaluate(&args[0], cells)? {
        Variant::Str(value) => Ok(Variant::Str(value)),
        Variant::Empty => Ok(Variant::Str(String::new().into())),
        _ => Ok(Variant::Error(ExcelError::Value)),
    }
}

pub(super) fn func_encodeurl(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("ENCODEURL requires 1 argument".into());
    }
    let text = to_str(&evaluate(&args[0], cells)?);
    let mut encoded = String::with_capacity(text.len());
    for byte in text.as_bytes() {
        if byte.is_ascii_alphanumeric() || matches!(*byte, b'-' | b'.' | b'_' | b'~') {
            encoded.push(*byte as char);
        } else {
            encoded.push('%');
            encoded.push(char::from(b"0123456789ABCDEF"[(byte >> 4) as usize]));
            encoded.push(char::from(b"0123456789ABCDEF"[(byte & 0x0f) as usize]));
        }
    }
    Ok(Variant::Str(encoded.into()))
}

/// Detect a small, deterministic language subset without contacting a
/// translation service. Excel's implementation is service-backed; returning
/// #N/A for ambiguous text is safer than claiming a language from weak
/// evidence.
pub(super) fn func_detectlanguage(
    args: &[FormulaExpr],
    cells: &CellMap,
) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("DETECTLANGUAGE requires 1 argument".into());
    }
    let text = match evaluate(&args[0], cells)? {
        Variant::Str(text) => text,
        _ => return Ok(Variant::Error(ExcelError::Value)),
    };
    if text.is_empty() || text.chars().count() > 32_768 {
        return Ok(Variant::Error(ExcelError::NA));
    }

    let mut script = None;
    for ch in text.chars() {
        let code = ch as u32;
        script = if (0x3040..=0x30ff).contains(&code) {
            Some("ja")
        } else if (0xac00..=0xd7af).contains(&code) {
            Some("ko")
        } else if (0x0600..=0x06ff).contains(&code) {
            Some("ar")
        } else if (0x0590..=0x05ff).contains(&code) {
            Some("he")
        } else if (0x0370..=0x03ff).contains(&code) {
            Some("el")
        } else if (0x0400..=0x04ff).contains(&code) {
            Some("ru")
        } else if (0x4e00..=0x9fff).contains(&code) {
            Some("zh")
        } else {
            script
        };
        if matches!(script, Some("ja" | "ko" | "ar" | "he" | "el" | "ru")) {
            break;
        }
    }
    if let Some(code) = script {
        return Ok(Variant::Str(code.into()));
    }

    let lower = text.to_lowercase();
    let words: Vec<&str> = lower
        .split(|ch: char| !ch.is_ascii_alphabetic())
        .filter(|word| !word.is_empty())
        .collect();
    let lexicons: [(&str, &[&str]); 5] = [
        (
            "en",
            &["the", "and", "of", "to", "is", "in", "hello", "world"],
        ),
        (
            "es",
            &["el", "la", "los", "las", "de", "que", "hola", "mundo"],
        ),
        (
            "fr",
            &["le", "la", "les", "des", "de", "que", "bonjour", "monde"],
        ),
        (
            "de",
            &["der", "die", "das", "und", "ist", "ich", "hallo", "welt"],
        ),
        ("it", &["il", "la", "gli", "dei", "che", "ciao", "mondo"]),
    ];
    let mut best = None;
    let mut best_score = 0usize;
    let mut tied = false;
    for (code, vocabulary) in lexicons {
        let score = words
            .iter()
            .filter(|word| vocabulary.contains(word))
            .count();
        if score > best_score {
            best = Some(code);
            best_score = score;
            tied = false;
        } else if score != 0 && score == best_score {
            tied = true;
        }
    }
    if best_score >= 2 && !tied {
        Ok(Variant::Str(best.unwrap().into()))
    } else {
        Ok(Variant::Error(ExcelError::NA))
    }
}

pub(super) fn regex_from_args(
    args: &[FormulaExpr],
    cells: &CellMap,
    pattern_index: usize,
    case_index: Option<usize>,
    name: &str,
) -> Result<Regex, String> {
    let pattern = to_str(&evaluate(&args[pattern_index], cells)?);
    let case_insensitive = if let Some(index) = case_index {
        if let Some(arg) = args.get(index) {
            let value = to_float(&evaluate(arg, cells)?)?;
            if !value.is_finite() || value.fract() != 0.0 || !(0.0..=1.0).contains(&value) {
                return Err(format!("{name}: case_sensitivity must be 0 or 1"));
            }
            value == 1.0
        } else {
            false
        }
    } else {
        false
    };
    let source = if case_insensitive {
        format!("(?i:{pattern})")
    } else {
        pattern
    };
    Regex::new(&source).map_err(|error| format!("{name}: invalid pattern: {error}"))
}

pub(super) fn func_regextest(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if !(2..=3).contains(&args.len()) {
        return Err("REGEXTEST requires 2 or 3 arguments".into());
    }
    let text = to_str(&evaluate(&args[0], cells)?);
    let regex = regex_from_args(args, cells, 1, Some(2), "REGEXTEST")?;
    Ok(Variant::Boolean(regex.is_match(&text)))
}

pub(super) fn func_regexextract(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if !(2..=4).contains(&args.len()) {
        return Err("REGEXEXTRACT requires 2 to 4 arguments".into());
    }
    let text = to_str(&evaluate(&args[0], cells)?);
    let mode = if let Some(arg) = args.get(2) {
        let value = to_float(&evaluate(arg, cells)?)?;
        if !value.is_finite() || value.fract() != 0.0 || !(0.0..=2.0).contains(&value) {
            return Ok(Variant::Error(ExcelError::Value));
        }
        value as u8
    } else {
        0
    };
    let regex = regex_from_args(args, cells, 1, Some(3), "REGEXEXTRACT")?;
    if mode == 1 {
        return Ok(Variant::Array(
            regex
                .find_iter(&text)
                .map(|matched| Variant::Str(matched.as_str().to_string().into()))
                .collect(),
        ));
    }
    let Some(captures) = regex.captures(&text) else {
        return Ok(Variant::Error(ExcelError::NA));
    };
    if mode == 2 {
        if regex.captures_len() <= 1 {
            return Ok(Variant::Error(ExcelError::NA));
        }
        return Ok(Variant::Array(
            captures
                .iter()
                .skip(1)
                .map(|capture| {
                    Variant::Str(
                        capture
                            .map_or(String::new(), |m| m.as_str().to_string())
                            .into(),
                    )
                })
                .collect(),
        ));
    }
    Ok(Variant::Str(
        (captures
            .get(0)
            .map_or(String::new(), |m| m.as_str().to_string()))
        .into(),
    ))
}

pub(super) fn func_regexreplace(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("REGEXREPLACE requires 3 arguments".into());
    }
    let text = to_str(&evaluate(&args[0], cells)?);
    let regex = regex_from_args(args, cells, 1, None, "REGEXREPLACE")?;
    let replacement = to_str(&evaluate(&args[2], cells)?);
    Ok(Variant::Str(
        regex
            .replace_all(&text, replacement.as_str())
            .to_string()
            .into(),
    ))
}

pub(super) fn func_proper(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("PROPER requires 1 argument".into());
    }
    let s = to_str(&evaluate(&args[0], cells)?);
    let mut cap = true;
    let result: String = s
        .chars()
        .map(|c| {
            let out = if cap {
                c.to_uppercase().next().unwrap_or(c)
            } else {
                c.to_lowercase().next().unwrap_or(c)
            };
            cap = !c.is_alphabetic();
            out
        })
        .collect();
    Ok(Variant::Str(result.into()))
}

pub(super) fn func_trim(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("TRIM requires 1 argument".into());
    }
    let s = to_str(&evaluate(&args[0], cells)?);
    // Only the ASCII space: a non-breaking space stays.
    let result = s
        .split(' ')
        .filter(|word| !word.is_empty())
        .collect::<Vec<_>>()
        .join(" ");
    Ok(Variant::Str(result.into()))
}

pub(super) fn func_clean(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("CLEAN requires 1 argument".into());
    }
    let text = to_str(&evaluate(&args[0], cells)?);
    Ok(Variant::Str(
        text.chars().filter(|c| *c as u32 > 31).collect(),
    ))
}

pub(super) fn func_t(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("T requires 1 argument".into());
    }
    match evaluate(&args[0], cells).unwrap_or(Variant::Empty) {
        Variant::Str(text) => Ok(Variant::Str(text)),
        Variant::Error(error) => Ok(Variant::Error(error)),
        _ => Ok(Variant::Str(String::new().into())),
    }
}

pub(super) fn grouped_decimal(mut text: String) -> String {
    let negative = text.starts_with('-');
    if negative {
        text.remove(0);
    }
    let (integer, fraction) = text.split_once('.').unwrap_or((&text, ""));
    let mut grouped = String::new();
    for (index, ch) in integer.chars().enumerate() {
        if index > 0 && (integer.len() - index).is_multiple_of(3) {
            grouped.push(',');
        }
        grouped.push(ch);
    }
    if !fraction.is_empty() {
        grouped.push('.');
        grouped.push_str(fraction);
    }
    if negative {
        format!("-{grouped}")
    } else {
        grouped
    }
}

pub(super) fn fixed_number(value: f64, decimals: i32, no_commas: bool) -> Result<String, String> {
    if !value.is_finite() || !(-100..=100).contains(&decimals) {
        return Err("FIXED: invalid number of decimals".into());
    }
    let factor = 10_f64.powi(decimals.abs());
    let rounded = if decimals >= 0 {
        sig15(value * factor).round() / factor
    } else {
        (value / factor).round() * factor
    };
    let text = if decimals >= 0 {
        format!("{rounded:.prec$}", prec = decimals as usize)
    } else {
        format!("{rounded:.0}")
    };
    // A negative number that rounds to zero shows no sign.
    let text = match text.strip_prefix('-') {
        Some(rest) if !rest.bytes().any(|b| matches!(b, b'1'..=b'9')) => rest.to_string(),
        _ => text,
    };
    Ok(if no_commas {
        text
    } else {
        grouped_decimal(text)
    })
}

pub(super) const THAI_DIGITS: [&str; 10] = [
    "ศูนย์",
    "หนึ่ง",
    "สอง",
    "สาม",
    "สี่",
    "ห้า",
    "หก",
    "เจ็ด",
    "แปด",
    "เก้า",
];

pub(super) fn thai_integer_group(mut value: u64) -> String {
    if value == 0 {
        return String::new();
    }
    let positions = ["", "สิบ", "ร้อย", "พัน", "หมื่น", "แสน"];
    let mut parts = Vec::new();
    for (position, suffix) in positions.iter().enumerate() {
        let digit = (value % 10) as usize;
        value /= 10;
        if digit != 0 {
            let word = if position == 1 && digit == 1 {
                "สิบ"
            } else if position == 1 && digit == 2 {
                "ยี่สิบ"
            } else if position == 0 && digit == 1 && value > 0 {
                "เอ็ด"
            } else {
                THAI_DIGITS[digit]
            };
            if position == 1 && (digit == 1 || digit == 2) {
                parts.push(word.to_string());
            } else {
                parts.push(format!("{}{}", word, suffix));
            }
        }
        if value == 0 {
            break;
        }
    }
    parts.into_iter().rev().collect()
}

pub(super) fn thai_integer(value: u64) -> String {
    if value == 0 {
        return THAI_DIGITS[0].to_string();
    }
    let mut groups = Vec::new();
    let mut remaining = value;
    while remaining > 0 {
        groups.push(remaining % 1_000_000);
        remaining /= 1_000_000;
    }
    groups
        .into_iter()
        .enumerate()
        .rev()
        .filter(|&(_, group)| group != 0)
        .map(|(index, group)| format!("{}{}", thai_integer_group(group), "ล้าน".repeat(index)))
        .collect()
}

pub(super) fn func_bahttext(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("BAHTTEXT requires 1 argument".into());
    }
    let value = to_float(&evaluate(&args[0], cells)?)?;
    if !value.is_finite() || value.abs() >= 1e15 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let scaled = (value.abs() * 100.0).round() as u64;
    let integer = scaled / 100;
    let satang = scaled % 100;
    let mut result = String::new();
    if value < 0.0 {
        result.push_str("ลบ");
    }
    result.push_str(&thai_integer(integer));
    result.push_str("บาท");
    if satang == 0 {
        result.push_str("ถ้วน");
    } else {
        result.push_str(&thai_integer(satang));
        result.push_str("สตางค์");
    }
    Ok(Variant::Str(result.into()))
}

pub(super) fn func_fixed(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() || args.len() > 3 {
        return Err("FIXED requires 1 to 3 arguments".into());
    }
    let value = to_float(&evaluate(&args[0], cells)?)?;
    let decimals = if args.len() >= 2 {
        to_float(&evaluate(&args[1], cells)?)? as i32
    } else {
        2
    };
    let no_commas = if args.len() == 3 {
        match evaluate(&args[2], cells)? {
            // Text that is neither a number nor TRUE/FALSE is not a logical.
            Variant::Str(text)
                if text.trim().parse::<f64>().is_err()
                    && !text.eq_ignore_ascii_case("true")
                    && !text.eq_ignore_ascii_case("false") =>
            {
                return Ok(Variant::Error(ExcelError::Value));
            }
            value => is_truthy(&value),
        }
    } else {
        false
    };
    fixed_number(value, decimals, no_commas).map(|text| Variant::Str(text.into()))
}

pub(super) fn func_dollar(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() || args.len() > 2 {
        return Err("DOLLAR requires 1 or 2 arguments".into());
    }
    let value = to_float(&evaluate(&args[0], cells)?)?;
    let japanese = crate::formula::current_locale() == crate::formula::FormulaLocale::JaJp;
    let decimals = if args.len() == 2 {
        to_float(&evaluate(&args[1], cells)?)? as i32
    } else if japanese {
        0
    } else {
        2
    };
    let magnitude =
        fixed_number(value.abs(), decimals, false).map_err(|e| format!("DOLLAR: {e}"))?;
    let text = if japanese {
        let sign = if value < 0.0 { "-" } else { "" };
        format!("¥{sign}{magnitude}")
    } else if value < 0.0 {
        format!("(${magnitude})")
    } else {
        format!("${magnitude}")
    };
    Ok(Variant::Str(text.into()))
}

pub(super) fn func_base(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 || args.len() > 3 {
        return Err("BASE requires 2 or 3 arguments".into());
    }
    let number = to_float(&evaluate(&args[0], cells)?)?.trunc();
    let radix = to_float(&evaluate(&args[1], cells)?)?;
    let min_length = if args.len() == 3 {
        to_float(&evaluate(&args[2], cells)?)?
    } else {
        0.0
    };
    if !number.is_finite()
        || number < 0.0
        || number.fract() != 0.0
        || !(2.0..=36.0).contains(&radix)
        || min_length < 0.0
        || min_length.fract() != 0.0
        || min_length > 255.0
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let mut n = number as u64;
    let radix = radix as u64;
    let digits = b"0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ";
    let mut result = if n == 0 {
        "0".to_string()
    } else {
        let mut out = String::new();
        while n > 0 {
            out.push(digits[(n % radix) as usize] as char);
            n /= radix;
        }
        out.chars().rev().collect()
    };
    while result.len() < min_length as usize {
        result.insert(0, '0');
    }
    Ok(Variant::Str(result.into()))
}

pub(super) fn func_decimal(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("DECIMAL requires 2 arguments".into());
    }
    let text = to_str(&evaluate(&args[0], cells)?);
    let radix = to_float(&evaluate(&args[1], cells)?)?;
    if !(2.0..=36.0).contains(&radix) || radix.fract() != 0.0 || text.is_empty() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    match u64::from_str_radix(&text, radix as u32) {
        Ok(value) => Ok(as_integer_if_whole(value as f64)),
        Err(_) => Ok(Variant::Error(ExcelError::Num)),
    }
}

pub(super) fn func_substitute(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 3 || args.len() > 4 {
        return Err("SUBSTITUTE requires 3 or 4 arguments".into());
    }
    let text = to_str(&evaluate(&args[0], cells)?);
    let old = to_str(&evaluate(&args[1], cells)?);
    let new = to_str(&evaluate(&args[2], cells)?);
    if old.is_empty() {
        return Ok(Variant::Str(text.into()));
    }
    if args.len() == 3 {
        let matches = text.matches(&old as &str).count();
        if text_too_long(
            (text.len() - matches * old.len()).saturating_add(matches.saturating_mul(new.len())),
        ) {
            return Ok(Variant::Error(ExcelError::Value));
        }
        return Ok(Variant::Str(
            text.replace(&old as &str, &new as &str).into(),
        ));
    }
    let instance = to_float(&evaluate(&args[3], cells)?)?;
    if instance < 1.0 {
        return Ok(Variant::Error(ExcelError::Value));
    }
    let instance = instance as usize;
    let mut result = String::new();
    let mut count = 0usize;
    let mut search_from = 0usize;
    let text_chars: Vec<char> = text.chars().collect();
    let old_chars: Vec<char> = old.chars().collect();
    let mut i = 0;
    while i <= text_chars.len().saturating_sub(old_chars.len()) {
        if text_chars[i..].starts_with(&old_chars) {
            count += 1;
            if count == instance {
                result.extend(text_chars[search_from..i].iter());
                result.push_str(&new);
                search_from = i + old_chars.len();
                i += old_chars.len();
                continue;
            }
        }
        i += 1;
    }
    result.extend(text_chars[search_from..].iter());
    Ok(Variant::Str(result.into()))
}

pub(super) fn func_replace(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 4 {
        return Err("REPLACE requires 4 arguments".into());
    }
    let text = to_str(&evaluate(&args[0], cells)?);
    let start = to_float(&evaluate(&args[1], cells)?)?;
    let len = to_float(&evaluate(&args[2], cells)?)?;
    if start.is_nan() || start < 1.0 || len.is_nan() || len < 0.0 {
        return Ok(Variant::Error(ExcelError::Value));
    }
    let new = to_str(&evaluate(&args[3], cells)?);
    let chars: Vec<char> = text.chars().collect();
    // A start past the end appends, as in Excel.
    let start = ((start as usize) - 1).min(chars.len());
    let end = start.saturating_add(len as usize).min(chars.len());
    let result: String = chars[..start]
        .iter()
        .chain(new.chars().collect::<Vec<_>>().iter())
        .chain(chars[end..].iter())
        .collect();
    Ok(Variant::Str(result.into()))
}

pub(super) fn func_replaceb(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 4 {
        return Err("REPLACEB requires 4 arguments".into());
    }
    let text = to_str(&evaluate(&args[0], cells)?);
    let start = to_float(&evaluate(&args[1], cells)?)?;
    let length = to_float(&evaluate(&args[2], cells)?)?;
    if !start.is_finite()
        || !length.is_finite()
        || start < 1.0
        || length < 0.0
        || start.fract() != 0.0
        || length.fract() != 0.0
    {
        return Err("REPLACEB: invalid byte position or length".into());
    }
    let new = to_str(&evaluate(&args[3], cells)?);
    let start_byte = start as usize - 1;
    let end_byte = start_byte.saturating_add(length as usize);
    let mut prefix = String::new();
    let mut suffix = String::new();
    let mut offset = 0;
    for ch in text.chars() {
        let next = offset + char_byte_width(ch);
        if next <= start_byte {
            prefix.push(ch);
        }
        if offset >= end_byte {
            suffix.push(ch);
        }
        offset = next;
    }
    Ok(Variant::Str(format!("{prefix}{new}{suffix}").into()))
}

pub(super) fn func_find(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 || args.len() > 3 {
        return Err("FIND requires 2 or 3 arguments".into());
    }
    let needle = to_str(&evaluate(&args[0], cells)?);
    let haystack = to_str(&evaluate(&args[1], cells)?);
    let start = if args.len() == 3 {
        (to_float(&evaluate(&args[2], cells)?)? as usize).saturating_sub(1)
    } else {
        0
    };
    let h_chars: Vec<char> = haystack.chars().collect();
    let n_chars: Vec<char> = needle.chars().collect();
    // An empty search string matches trivially at `start` (real Excel: `FIND("","abc")` is
    // 1, `FIND("","abc",3)` is 3) -- mirrors VBA InStr's identical "empty needle -> return
    // start position" convention (`src/vm/mod.rs`). Handled before the `.windows()` call
    // below, which panics on a zero window size (`slice::windows` requires non-zero) --
    // found by the fuzz corpus on `FIND("","...")`.
    if n_chars.is_empty() {
        return if start > h_chars.len() {
            Err("FIND: value not found".into())
        } else {
            Ok(Variant::Integer((start + 1) as i64))
        };
    }
    // `start` beyond the haystack has no match -- guarded explicitly rather than letting
    // `h_chars[start..]` panic on an out-of-bounds slice.
    if start >= h_chars.len() {
        return Err("FIND: value not found".into());
    }
    let pos = h_chars[start..]
        .windows(n_chars.len())
        .position(|w| w == n_chars.as_slice());
    pos.map(|p| Variant::Integer((start + p + 1) as i64))
        .ok_or_else(|| "FIND: value not found".into())
}

pub(super) fn func_findb(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 || args.len() > 3 {
        return Err("FINDB requires 2 or 3 arguments".into());
    }
    let needle = to_str(&evaluate(&args[0], cells)?);
    let haystack = to_str(&evaluate(&args[1], cells)?);
    let start_byte = if args.len() == 3 {
        let start = to_float(&evaluate(&args[2], cells)?)?;
        if !start.is_finite() || start < 1.0 || start.fract() != 0.0 {
            return Err("FINDB: invalid start position".into());
        }
        start as usize - 1
    } else {
        0
    };
    let hay_chars: Vec<char> = haystack.chars().collect();
    let needle_chars: Vec<char> = needle.chars().collect();
    if needle_chars.is_empty() {
        return if start_byte <= str_byte_len(&haystack) {
            Ok(Variant::Integer((start_byte + 1) as i64))
        } else {
            Err("FINDB: value not found".into())
        };
    }
    let mut byte_offset = 0;
    for (index, _) in hay_chars.iter().enumerate() {
        if byte_offset >= start_byte && hay_chars[index..].starts_with(&needle_chars) {
            return Ok(Variant::Integer((byte_offset + 1) as i64));
        }
        byte_offset += char_byte_width(hay_chars[index]);
    }
    Err("FINDB: value not found".into())
}

pub(super) fn func_search(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 || args.len() > 3 {
        return Err("SEARCH requires 2 or 3 arguments".into());
    }
    let needle = to_str(&evaluate(&args[0], cells)?).to_uppercase();
    let haystack = operator_operand(&args[1], cells)?.0;
    let start = if args.len() == 3 {
        (to_float(&evaluate(&args[2], cells)?)? as usize).saturating_sub(1)
    } else {
        0
    };
    let n_chars: Vec<char> = needle.chars().collect();
    // wildcard-aware case-insensitive search
    let find = |haystack: &Variant| {
        let h_upper: Vec<char> = to_str(haystack)
            .chars()
            .map(|c| c.to_uppercase().next().unwrap_or(c))
            .collect();
        for i in start..=h_upper.len() {
            match wildcard_match_prefix(&h_upper[i..], &n_chars) {
                PrefixMatch::Yes => return Some(Variant::Integer((i + 1) as i64)),
                PrefixMatch::No => {}
                PrefixMatch::Never => break,
            }
        }
        None
    };
    if let Variant::Array(_) = haystack {
        return Ok(for_each_value(haystack, |item| {
            find(item).unwrap_or(Variant::Error(ExcelError::Value))
        }));
    }
    find(&haystack).ok_or_else(|| "SEARCH: value not found".into())
}

pub(super) fn func_searchb(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 || args.len() > 3 {
        return Err("SEARCHB requires 2 or 3 arguments".into());
    }
    let needle = to_str(&evaluate(&args[0], cells)?).to_uppercase();
    let haystack = to_str(&evaluate(&args[1], cells)?);
    let start_byte = if args.len() == 3 {
        let start = to_float(&evaluate(&args[2], cells)?)?;
        if !start.is_finite() || start < 1.0 || start.fract() != 0.0 {
            return Err("SEARCHB: invalid start position".into());
        }
        start as usize - 1
    } else {
        0
    };
    let hay_chars: Vec<char> = haystack.chars().collect();
    let hay_upper: Vec<char> = hay_chars
        .iter()
        .map(|ch| ch.to_uppercase().next().unwrap_or(*ch))
        .collect();
    let needle_chars: Vec<char> = needle.chars().collect();
    let mut byte_offset = 0;
    for (index, _) in hay_chars.iter().enumerate() {
        if byte_offset >= start_byte {
            match wildcard_match_prefix(&hay_upper[index..], &needle_chars) {
                PrefixMatch::Yes => return Ok(Variant::Integer((byte_offset + 1) as i64)),
                PrefixMatch::No => {}
                PrefixMatch::Never => break,
            }
        }
        byte_offset += char_byte_width(hay_chars[index]);
    }
    Err("SEARCHB: value not found".into())
}

pub(super) fn func_exact(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("EXACT requires 2 arguments".into());
    }
    let a = to_str(&evaluate(&args[0], cells)?);
    let b = to_str(&evaluate(&args[1], cells)?);
    Ok(Variant::Boolean(a == b))
}

pub(super) fn func_hyperlink(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() || args.len() > 2 {
        return Err("HYPERLINK requires 1 or 2 arguments".into());
    }
    let link_location = to_str(&evaluate(&args[0], cells)?);
    let friendly_name = if args.len() == 2 {
        to_str(&evaluate(&args[1], cells)?)
    } else {
        link_location
    };
    Ok(Variant::Str(friendly_name.into()))
}

pub(super) fn func_textjoin(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 3 {
        return Err("TEXTJOIN requires at least 3 arguments".into());
    }
    let delim = to_str(&evaluate(&args[0], cells)?);
    let ignore_empty = is_truthy(&evaluate(&args[1], cells)?);
    let parts: Vec<String> = collect_all(&args[2..], cells)?
        .iter()
        .map(to_str)
        .filter(|s| !ignore_empty || !s.is_empty())
        .collect();
    let total = parts
        .iter()
        .map(String::len)
        .sum::<usize>()
        .saturating_add(delim.len().saturating_mul(parts.len().saturating_sub(1)));
    if text_too_long(total) {
        return Ok(Variant::Error(ExcelError::Value));
    }
    Ok(Variant::Str(parts.join(&delim).into()))
}

pub(super) fn func_value(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("VALUE requires 1 argument".into());
    }
    let value = evaluate(&args[0], cells)?;
    match value {
        Variant::Error(_) => return Ok(value),
        Variant::Integer(_) | Variant::Float(_) => return Ok(value),
        _ => {}
    }
    let s = to_str(&value);
    super::text_number::text_to_number(&s)
        .map(as_integer_if_whole)
        .ok_or_else(|| format!("VALUE: cannot convert '{}' to number", s))
}

pub(super) fn func_rept(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("REPT requires 2 arguments".into());
    }
    let text = to_str(&evaluate(&args[0], cells)?);
    let n = to_float(&evaluate(&args[1], cells)?)? as i64;
    if n < 0 {
        return Ok(Variant::Error(ExcelError::Value));
    }
    if text.chars().count().saturating_mul(n as usize) > 32_767 {
        return Ok(Variant::Error(ExcelError::Value));
    }
    Ok(Variant::Str(text.repeat(n as usize).into()))
}

pub(super) fn func_numbervalue(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() || args.len() > 3 {
        return Err("NUMBERVALUE requires 1 to 3 arguments".into());
    }
    let text = to_str(&evaluate(&args[0], cells)?);
    let text = crate::formula::cjk::normalize_fullwidth_number(&text).unwrap_or(text);
    let dec = if args.len() >= 2 {
        to_str(&evaluate(&args[1], cells)?)
    } else {
        ".".into()
    };
    let grp = if args.len() >= 3 {
        to_str(&evaluate(&args[2], cells)?)
    } else {
        ",".into()
    };
    if dec.is_empty() || dec == grp {
        return Ok(Variant::Error(ExcelError::Value));
    }
    if text.trim().is_empty() {
        return Ok(Variant::Integer(0));
    }
    let mut normalized = text.replace(grp.as_str(), "").replace(dec.as_str(), ".");
    normalized.retain(|c| !c.is_whitespace());
    // Each trailing % divides by 100.
    let percents = normalized.len() - normalized.trim_end_matches('%').len();
    match normalized.trim_end_matches('%').parse::<f64>() {
        Ok(n) => Ok(as_integer_if_whole(
            n / 100f64.powi(i32::try_from(percents).unwrap_or(i32::MAX)),
        )),
        Err(_) => Ok(Variant::Error(ExcelError::Value)),
    }
}

pub(super) fn func_char(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("CHAR requires 1 argument".into());
    }
    let n = to_float(&evaluate(&args[0], cells)?)? as u32;
    if !(1..=255).contains(&n) {
        return Ok(Variant::Error(ExcelError::Value));
    }
    // In Japanese Excel `CHAR(128)` to `CHAR(159)` are Shift_JIS bytes that
    // are no character by themselves.
    if (0x80..=0x9F).contains(&n)
        && crate::formula::current_locale() == crate::formula::FormulaLocale::JaJp
    {
        return Ok(Variant::Str(String::new().into()));
    }
    crate::formula::cjk::cp1252_high(n)
        .or_else(|| char::from_u32(n))
        .map(|c| Variant::Str(c.to_string().into()))
        .ok_or_else(|| format!("CHAR: invalid code {}", n))
}

pub(super) fn func_code(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("CODE requires 1 argument".into());
    }
    let s = to_str(&evaluate(&args[0], cells)?);
    s.chars()
        .next()
        .map(|c| Variant::Integer(c as i64))
        .ok_or_else(|| "CODE: empty string".into())
}

/// Return the Unicode scalar value requested by UNICHAR.
///
/// UNICHAR is deliberately separate from CHAR: CHAR is the legacy character
/// function, while UNICHAR accepts the full Unicode scalar range and must not
/// manufacture UTF-16 surrogate code points.
pub(super) fn func_unichar(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("UNICHAR requires 1 argument".into());
    }
    let value = match to_float(&evaluate(&args[0], cells)?) {
        Ok(value) if value.is_finite() && value.fract() == 0.0 => value,
        _ => return Ok(Variant::Error(ExcelError::Value)),
    };
    if !(1.0..=0x10_FFFF as f64).contains(&value) {
        return Ok(Variant::Error(ExcelError::Value));
    }
    match char::from_u32(value as u32) {
        Some(character) => Ok(Variant::Str(character.to_string().into())),
        None => Ok(Variant::Error(ExcelError::Value)),
    }
}

/// Return the Unicode scalar value of the first character in a string.
pub(super) fn func_unicode(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("UNICODE requires 1 argument".into());
    }
    let text = to_str(&evaluate(&args[0], cells)?);
    match text.chars().next() {
        Some(character) => Ok(Variant::Integer(character as i64)),
        None => Ok(Variant::Error(ExcelError::Value)),
    }
}

pub(super) fn func_asc(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("ASC requires 1 argument".into());
    }
    let s = to_str(&evaluate(&args[0], cells)?);
    Ok(Variant::Str(crate::formula::cjk::to_halfwidth(&s).into()))
}

pub(super) fn func_jis(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("JIS requires 1 argument".into());
    }
    let s = to_str(&evaluate(&args[0], cells)?);
    Ok(Variant::Str(crate::formula::cjk::to_fullwidth(&s).into()))
}
