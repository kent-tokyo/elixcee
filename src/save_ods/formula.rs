//! Excel formula text to OpenFormula.

/// Functions LibreOffice reads only under Microsoft's namespace.
const MICROSOFT_FUNCTIONS: [&str; 22] = [
    "AGGREGATE",
    "CEILING.MATH",
    "CEILING.PRECISE",
    "CONCAT",
    "FILTER",
    "FLOOR.MATH",
    "FLOOR.PRECISE",
    "IFS",
    "LET",
    "MAXIFS",
    "MINIFS",
    "RANDARRAY",
    "SEQUENCE",
    "SORT",
    "SORTBY",
    "STDEV.P",
    "STDEV.S",
    "SWITCH",
    "TEXTJOIN",
    "UNIQUE",
    "XLOOKUP",
    "XMATCH",
];

/// `SUM(Data!A1:B2,1)` as `of:=SUM([$Data.A1:.B2];1)`. `None` for what has no
/// translation here: defined names, table and external references, and the
/// intersection operator.
pub(super) fn excel_formula_to_odf(formula: &str) -> Option<String> {
    let body = formula.strip_prefix('=').unwrap_or(formula);
    let chars: Vec<char> = body.chars().collect();
    let mut out = String::from("of:=");
    let mut braces = 0usize;
    // Whether the last token was a value, so that a space followed by another
    // value is the intersection operator.
    let mut after_value = false;
    let mut spaced = false;
    let mut i = 0;
    while i < chars.len() {
        let c = chars[i];
        if c == ' ' || c == '\n' {
            spaced = true;
            out.push(c);
            i += 1;
            continue;
        }
        let starts_value = c == '\'' || c == '$' || c == '_' || c.is_alphanumeric();
        if starts_value && after_value && spaced {
            return None;
        }
        spaced = false;
        after_value = starts_value || matches!(c, '"' | ')' | '}' | '#' | '%');
        match c {
            '"' => {
                let mut end = i + 1;
                loop {
                    match chars.get(end)? {
                        '"' if chars.get(end + 1) == Some(&'"') => end += 2,
                        '"' => break,
                        _ => end += 1,
                    }
                }
                out.extend(&chars[i..=end]);
                i = end + 1;
                continue;
            }
            '#' => {
                out.push('#');
                i += 1;
                while i < chars.len() && (chars[i].is_ascii_alphanumeric() || chars[i] == '/') {
                    out.push(chars[i]);
                    i += 1;
                }
                if matches!(chars.get(i), Some('!' | '?')) {
                    out.push(chars[i]);
                    i += 1;
                }
                continue;
            }
            '[' | ']' | '@' => return None,
            '{' => {
                braces += 1;
                out.push('{');
            }
            '}' => {
                braces = braces.saturating_sub(1);
                out.push('}');
            }
            ',' => out.push(';'),
            ';' if braces > 0 => out.push('|'),
            c if starts_value => {
                let (token, used) = value_token(&chars[i..], c)?;
                out.push_str(&token);
                i += used;
                continue;
            }
            c => out.push(c),
        }
        i += 1;
    }
    Some(out)
}

fn word_char(c: char) -> bool {
    c.is_alphanumeric() || matches!(c, '_' | '.' | '$')
}

/// The reference, function name, number or boolean at the start of `chars`.
fn value_token(chars: &[char], first: char) -> Option<(String, usize)> {
    let mut i = 0;
    let mut sheet = None;
    if first == '\'' {
        let mut end = 1;
        loop {
            match chars.get(end)? {
                '\'' if chars.get(end + 1) == Some(&'\'') => end += 2,
                '\'' => break,
                _ => end += 1,
            }
        }
        if chars.get(end + 1) != Some(&'!') {
            return None;
        }
        sheet = Some(chars[..=end].iter().collect::<String>());
        i = end + 2;
    }
    let mut end = i;
    while end < chars.len() && word_char(chars[end]) {
        end += 1;
    }
    if sheet.is_none() && chars.get(end) == Some(&'!') {
        sheet = Some(chars[..end].iter().collect());
        i = end + 1;
        end = i;
        while end < chars.len() && word_char(chars[end]) {
            end += 1;
        }
    }
    let word: String = chars[i..end].iter().collect();
    if word.is_empty() {
        return None;
    }
    if sheet.is_none() {
        if chars.get(end) == Some(&'(') {
            let name = word.strip_prefix("_xlfn.").unwrap_or(&word);
            let name = name.strip_prefix("_xlws.").unwrap_or(name);
            let upper = name.to_ascii_uppercase();
            let name = if MICROSOFT_FUNCTIONS.contains(&upper.as_str()) {
                format!("COM.MICROSOFT.{upper}")
            } else {
                name.to_string()
            };
            return Some((name, end));
        }
        if word.eq_ignore_ascii_case("TRUE") || word.eq_ignore_ascii_case("FALSE") {
            return Some((format!("{}()", word.to_ascii_uppercase()), end));
        }
    }
    // A range: a second part of the same shape after `:`.
    let mut second = None;
    if chars.get(end) == Some(&':') {
        let start = end + 1;
        let mut stop = start;
        while stop < chars.len() && word_char(chars[stop]) {
            stop += 1;
        }
        second = Some(chars[start..stop].iter().collect::<String>());
        if chars.get(stop) == Some(&'!') {
            return None;
        }
        end = stop;
    }
    let shape = reference_shape(&word);
    let is_reference = match &second {
        Some(second) => shape.is_some() && reference_shape(second) == shape,
        None => shape == Some(Shape::Cell),
    };
    if !is_reference {
        // A number (`1.5`, or `1E5` in a formula written by hand), otherwise
        // a defined name.
        return (sheet.is_none() && second.is_none() && word.parse::<f64>().is_ok())
            .then_some((word, end));
    }
    let mut out = String::from("[");
    if let Some(sheet) = sheet {
        out.push('$');
        out.push_str(&sheet);
    }
    out.push('.');
    out.push_str(&word);
    if let Some(second) = second {
        out.push_str(":.");
        out.push_str(&second);
    }
    out.push(']');
    Some((out, end))
}

#[derive(Debug, PartialEq, Eq)]
enum Shape {
    Cell,
    Column,
    Row,
}

fn reference_shape(word: &str) -> Option<Shape> {
    let rest = word.strip_prefix('$').unwrap_or(word);
    let letters = rest.chars().take_while(char::is_ascii_alphabetic).count();
    if letters > 3 {
        return None;
    }
    let tail = &rest[letters..];
    let tail = if letters > 0 {
        tail.strip_prefix('$').unwrap_or(tail)
    } else {
        tail
    };
    if !tail.bytes().all(|b| b.is_ascii_digit()) {
        return None;
    }
    match (letters, tail.is_empty()) {
        (0, false) => Some(Shape::Row),
        (_, true) if letters > 0 => Some(Shape::Column),
        (_, false) => Some(Shape::Cell),
        _ => None,
    }
}

#[cfg(test)]
mod tests {
    use super::excel_formula_to_odf;

    #[test]
    fn excel_formulas_become_open_formula() {
        for (excel, odf) in [
            ("A1+$B$2", "of:=[.A1]+[.$B$2]"),
            ("=SUM(A1:B2,1.5)", "of:=SUM([.A1:.B2];1.5)"),
            (
                "Data!A1*'My sheet'!B2:C3",
                "of:=[$Data.A1]*[$'My sheet'.B2:.C3]",
            ),
            ("SUM(A:A,1:3)", "of:=SUM([.A:.A];[.1:.3])"),
            (
                "IF(A1>0,\"a,b;c\",TRUE)",
                "of:=IF([.A1]>0;\"a,b;c\";TRUE())",
            ),
            ("SUM({1,2;3,4})", "of:=SUM({1;2|3;4})"),
            (
                "_xlfn.CONCAT(A1,#N/A)",
                "of:=COM.MICROSOFT.CONCAT([.A1];#N/A)",
            ),
            ("LOG10(100)", "of:=LOG10(100)"),
            ("50%*A1", "of:=50%*[.A1]"),
        ] {
            assert_eq!(excel_formula_to_odf(excel).as_deref(), Some(odf), "{excel}");
        }
        for excel in [
            "Total*2",
            "Table1[Qty]",
            "[1]Sheet1!A1",
            "A1:B2 B1:C2",
            "@A1",
        ] {
            assert_eq!(excel_formula_to_odf(excel), None, "{excel}");
        }
    }
}
