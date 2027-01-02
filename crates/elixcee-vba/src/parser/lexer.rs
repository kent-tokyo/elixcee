//! VBA tokenizer.

use super::*;

#[derive(Debug, Clone, PartialEq)]
pub(super) enum Tok {
    Int(i64),
    Float(f64),
    Str(String),
    DateLit(String), // `#1/2/2020#`, evaluated through CDate
    Ident(String),   // always lowercase
    // Comparison operators
    Eq,
    Ne,
    Lt,
    Le,
    Gt,
    Ge,
    // Arithmetic / string
    Plus,
    Minus,
    Star,
    Slash,
    Amp,
    Backslash, // integer division (`\`)
    Caret,     // exponentiation (`^`)
    // Punctuation
    LParen,
    RParen,
    Comma,
    Dot,
    ColonEq,
    Colon,
    // End of line
    Newline,
    Eof,
}

pub(super) type TokenizeOutput = (Vec<Tok>, Vec<(u32, u32)>);
pub(super) type ParsedParams = (Vec<String>, Vec<Option<String>>, Vec<ParamMode>);

pub(super) fn tokenize(input: &str) -> Result<TokenizeOutput, String> {
    let chars: Vec<char> = input.chars().collect();
    let mut pos = 0;
    let mut toks: Vec<Tok> = Vec::new();
    // Parallel (start, end) char-offset span per token in `toks`.
    let mut spans: Vec<(u32, u32)> = Vec::new();

    macro_rules! ch {
        () => {
            chars[pos]
        };
    }

    while pos < chars.len() {
        let tok_start = pos;
        match chars[pos] {
            ' ' | '\t' => {
                pos += 1;
            }
            '\'' => {
                while pos < chars.len() && chars[pos] != '\n' && chars[pos] != '\r' {
                    pos += 1;
                }
            }
            '\r' => {
                pos += 1;
                if pos < chars.len() && chars[pos] == '\n' {
                    pos += 1;
                }
                push_nl(&mut toks);
            }
            '\n' => {
                pos += 1;
                push_nl(&mut toks);
            }
            '"' => {
                pos += 1;
                let mut s = String::new();
                loop {
                    if pos >= chars.len() {
                        break;
                    }
                    if chars[pos] == '"' {
                        pos += 1;
                        if pos < chars.len() && chars[pos] == '"' {
                            s.push('"');
                            pos += 1;
                        } else {
                            break;
                        }
                    } else {
                        s.push(chars[pos]);
                        pos += 1;
                    }
                }
                toks.push(Tok::Str(s));
            }
            '<' => {
                pos += 1;
                if pos < chars.len() && ch!() == '>' {
                    pos += 1;
                    toks.push(Tok::Ne);
                } else if pos < chars.len() && ch!() == '=' {
                    pos += 1;
                    toks.push(Tok::Le);
                } else {
                    toks.push(Tok::Lt);
                }
            }
            '>' => {
                pos += 1;
                if pos < chars.len() && ch!() == '=' {
                    pos += 1;
                    toks.push(Tok::Ge);
                } else {
                    toks.push(Tok::Gt);
                }
            }
            '=' => {
                pos += 1;
                toks.push(Tok::Eq);
            }
            '+' => {
                pos += 1;
                toks.push(Tok::Plus);
            }
            '-' => {
                pos += 1;
                toks.push(Tok::Minus);
            }
            '*' => {
                pos += 1;
                toks.push(Tok::Star);
            }
            '/' => {
                pos += 1;
                toks.push(Tok::Slash);
            }
            '&' => {
                if let Some((value, end)) = radix_literal(&chars, pos) {
                    pos = end;
                    toks.push(Tok::Int(value));
                } else {
                    pos += 1;
                    toks.push(Tok::Amp);
                }
            }
            '\\' => {
                pos += 1;
                toks.push(Tok::Backslash);
            }
            '^' => {
                pos += 1;
                toks.push(Tok::Caret);
            }
            // Right after a number, `#` is its Double suffix, not a date.
            '#' if !(pos > 0 && (chars[pos - 1].is_ascii_digit() || chars[pos - 1] == '.'))
                && date_literal_end(&chars, pos).is_some() =>
            {
                let end = date_literal_end(&chars, pos).unwrap_or(pos);
                let text: String = chars[pos + 1..end].iter().collect();
                pos = end + 1;
                toks.push(Tok::DateLit(text.trim().to_string()));
            }
            '(' => {
                pos += 1;
                toks.push(Tok::LParen);
            }
            ')' => {
                pos += 1;
                toks.push(Tok::RParen);
            }
            ',' => {
                pos += 1;
                toks.push(Tok::Comma);
            }
            '.' => {
                pos += 1;
                toks.push(Tok::Dot);
            }
            ':' => {
                pos += 1;
                if pos < chars.len() && ch!() == '=' {
                    pos += 1;
                    toks.push(Tok::ColonEq);
                } else {
                    toks.push(Tok::Colon);
                }
            }
            '_' => {
                // Line continuation: _ at end of line
                pos += 1;
                while pos < chars.len() && (chars[pos] == ' ' || chars[pos] == '\t') {
                    pos += 1;
                }
                if pos < chars.len() && (chars[pos] == '\n' || chars[pos] == '\r') {
                    if chars[pos] == '\r' {
                        pos += 1;
                    }
                    if pos < chars.len() && chars[pos] == '\n' {
                        pos += 1;
                    }
                    // continuation: don't emit Newline, keep parsing next line
                }
            }
            c if c.is_ascii_digit() => {
                let start = pos;
                while pos < chars.len() && chars[pos].is_ascii_digit() {
                    pos += 1;
                }
                let mut is_float = false;
                if pos < chars.len()
                    && chars[pos] == '.'
                    && pos + 1 < chars.len()
                    && chars[pos + 1].is_ascii_digit()
                {
                    pos += 1;
                    while pos < chars.len() && chars[pos].is_ascii_digit() {
                        pos += 1;
                    }
                    is_float = true;
                }
                // Scientific notation: `1E3`, `1.5E-2`, `2e+10`.
                if pos < chars.len() && matches!(chars[pos], 'e' | 'E') {
                    let sign = usize::from(matches!(chars.get(pos + 1), Some('+' | '-')));
                    if chars.get(pos + 1 + sign).is_some_and(char::is_ascii_digit) {
                        pos += 1 + sign;
                        while pos < chars.len() && chars[pos].is_ascii_digit() {
                            pos += 1;
                        }
                        is_float = true;
                    }
                }
                if is_float {
                    let s: String = chars[start..pos].iter().collect();
                    let value: f64 = s.parse().unwrap_or(f64::INFINITY);
                    if !value.is_finite() {
                        return Err(format!("Overflow: numeric literal {s} is too large"));
                    }
                    toks.push(Tok::Float(value));
                } else {
                    let s: String = chars[start..pos].iter().collect();
                    // A literal wider than i64 — reuse the existing Float
                    // representation (the branch just above) rather than adding a
                    // new error path. f64::parse on an all-digit string never
                    // errors, so this can't panic the way the previous
                    // unconditional Int unwrap() did (found by fuzz_vba_parser).
                    match s.parse::<i64>() {
                        Ok(n) => toks.push(Tok::Int(n)),
                        Err(_) => toks.push(Tok::Float(s.parse().unwrap())),
                    }
                    if long_suffix(&chars, pos) {
                        pos += 1;
                    }
                }
            }
            // VBA identifiers may use any letter of the code page, so Japanese,
            // Chinese, Korean and accented names (`Sub 集計()`, `zamówienia`)
            // are identifiers too.
            c if c.is_alphabetic() => {
                let start = pos;
                while pos < chars.len() && (chars[pos].is_alphanumeric() || chars[pos] == '_') {
                    pos += 1;
                }
                if pos - start > MAX_VBA_IDENTIFIER_CHARS {
                    return Err(format!(
                        "VBA identifier is too long ({} characters; maximum is {})",
                        pos - start,
                        MAX_VBA_IDENTIFIER_CHARS
                    ));
                }
                let s: String = chars[start..pos].iter().collect::<String>().to_lowercase();
                toks.push(Tok::Ident(s));
            }
            _ => {
                pos += 1;
            }
        }
        // The match arm above pushed 0 or 1 tokens (0 for whitespace/comments/
        // line continuations) — record the same (tok_start, pos) span for
        // however many it actually pushed, without touching any arm above.
        while spans.len() < toks.len() {
            spans.push((tok_start as u32, pos as u32));
        }
    }
    toks.push(Tok::Eof);
    spans.push((pos as u32, pos as u32));
    Ok((toks, spans))
}

/// For a `#` at `start`, the index of the `#` that closes a date literal
/// (`#2020-01-02#`, `#1/2/2020 6:00 PM#`, `#18:30#`) on the same line. The
/// body must look like a date or time; anything else (`#1` file numbers) is
/// not a date literal.
/// `&HFF`, `&O17` and their `&`-suffixed Long forms, as the value and the
/// position after it. Without the suffix, up to 16 bits are an Integer, so
/// `&HFFFF` is -1.
fn radix_literal(chars: &[char], start: usize) -> Option<(i64, usize)> {
    let radix = match chars.get(start + 1)? {
        'h' | 'H' => 16,
        'o' | 'O' => 8,
        _ => return None,
    };
    let first = start + 2;
    let mut end = first;
    while chars.get(end).is_some_and(|c| c.is_digit(radix)) {
        end += 1;
    }
    let digits: String = chars[first..end].iter().collect();
    let raw = u64::from_str_radix(&digits, radix).ok()?;
    let long = chars.get(end) == Some(&'&');
    if long {
        end += 1;
    }
    if chars
        .get(end)
        .is_some_and(|c| c.is_alphanumeric() || *c == '_')
    {
        return None;
    }
    let value = match u32::try_from(raw) {
        Ok(n) if !long && n <= 0xFFFF => i64::from(n as u16 as i16),
        Ok(n) => i64::from(n as i32),
        Err(_) => return None,
    };
    Some((value, end))
}

/// A `&` right after digits that declares a Long (`200& * 2`) rather than
/// joining strings: only an operator or the end of the expression follows.
fn long_suffix(chars: &[char], pos: usize) -> bool {
    chars.get(pos) == Some(&'&')
        && chars[pos + 1..]
            .iter()
            .find(|c| !matches!(c, ' ' | '\t'))
            .is_none_or(|c| matches!(c, ')' | ',' | '*' | '+' | '-' | '/' | ':' | '\r' | '\n'))
}

pub(super) fn date_literal_end(chars: &[char], start: usize) -> Option<usize> {
    let mut i = start + 1;
    while i < chars.len() && i - start <= 40 {
        match chars[i] {
            '#' => {
                let body = &chars[start + 1..i];
                let has_digit = body.iter().any(|c| c.is_ascii_digit());
                let has_sep = body.iter().any(|c| matches!(c, '/' | '-' | ':'));
                let allowed = body.iter().all(|c| {
                    c.is_ascii_digit()
                        || matches!(c, '/' | '-' | ':' | ' ' | 'a' | 'A' | 'p' | 'P' | 'm' | 'M')
                });
                return (has_digit && has_sep && allowed).then_some(i);
            }
            '\n' | '\r' => return None,
            _ => i += 1,
        }
    }
    None
}

// Only push Newline if last token isn't already one (collapse runs)
pub(super) fn push_nl(toks: &mut Vec<Tok>) {
    if !matches!(toks.last(), Some(Tok::Newline)) {
        toks.push(Tok::Newline);
    }
}

// ── Parser ────────────────────────────────────────────────────────────────────
