//! A formula written relative to the cell that holds it, so that the copies
//! Excel makes when filling down or across compare equal.

use crate::formula::{RefOccurrence, parse_with_refs};

/// `formula` with every reference blanked out: what stays the same when rows
/// or columns are inserted around the cell or what it refers to.
pub(crate) fn formula_shape(formula: &str) -> Option<String> {
    let input = formula.trim().trim_start_matches('=');
    let (_, refs) = parse_with_refs(input).ok()?;
    let mut spans: Vec<(usize, usize)> = refs
        .iter()
        .flat_map(|r| match r {
            RefOccurrence::Cell { span, .. } => [Some(*span), None],
            RefOccurrence::Range {
                c1_span, c2_span, ..
            } => [Some(*c1_span), Some(*c2_span)],
        })
        .flatten()
        .collect();
    spans.sort_unstable();
    let chars: Vec<char> = input.chars().collect();
    let mut out = String::new();
    let mut at = 0;
    for (start, end) in spans {
        out.extend(&chars[at..start]);
        out.push('@');
        at = end;
    }
    out.extend(&chars[at..]);
    Some(out)
}

/// `formula` as seen from `(row, col)`, with references in R1C1 style and
/// letter case and insignificant spaces removed. `None` if it cannot be
/// parsed, so that an unsupported formula is never reported as odd.
pub fn relative_formula(formula: &str, row: u32, col: u32) -> Option<String> {
    let input = formula.trim().trim_start_matches('=');
    let (_, refs) = parse_with_refs(input).ok()?;
    let chars: Vec<char> = input.chars().collect();
    let mut patches: Vec<(usize, usize, String)> = Vec::new();
    for r in &refs {
        match r {
            RefOccurrence::Cell {
                span,
                col: c,
                row: r,
                abs_col,
                abs_row,
                ..
            } => {
                let text = corner(&chars, *span, (*r, *c), (*abs_row, *abs_col), (row, col));
                patches.push((span.0, span.1, text));
            }
            RefOccurrence::Range {
                r1,
                c1,
                abs_r1,
                abs_c1,
                c1_span,
                r2,
                c2,
                abs_r2,
                abs_c2,
                c2_span,
                ..
            } => {
                let first = corner(&chars, *c1_span, (*r1, *c1), (*abs_r1, *abs_c1), (row, col));
                let second = corner(&chars, *c2_span, (*r2, *c2), (*abs_r2, *abs_c2), (row, col));
                patches.push((c1_span.0, c1_span.1, first));
                patches.push((c2_span.0, c2_span.1, second));
            }
        }
    }
    patches.sort_by_key(|p| p.0);
    let mut out = String::new();
    let mut at = 0;
    for (start, end, text) in patches {
        if start < at || end > chars.len() {
            return None;
        }
        out.extend(&chars[at..start]);
        out.push_str(&text);
        at = end;
    }
    out.extend(&chars[at..]);
    Some(canonical(&out))
}

fn corner(
    chars: &[char],
    span: (usize, usize),
    (row, col): (u32, u32),
    (abs_row, abs_col): (bool, bool),
    (host_row, host_col): (u32, u32),
) -> String {
    let text = chars.get(span.0..span.1).unwrap_or_default();
    let has_col = text.iter().any(|c| c.is_ascii_alphabetic());
    let has_row = text.iter().any(char::is_ascii_digit);
    let part = |letter: char, value: u32, host: u32, absolute: bool| {
        if absolute {
            format!("{letter}{value}")
        } else {
            format!("{letter}[{}]", i64::from(value) - i64::from(host))
        }
    };
    let mut out = String::new();
    if has_row {
        out.push_str(&part('R', row, host_row, abs_row));
    }
    if has_col {
        out.push_str(&part('C', col, host_col, abs_col));
    }
    out
}

/// Upper-cases everything outside string literals and drops spaces that do
/// not separate two operands.
fn canonical(text: &str) -> String {
    let mut out = String::new();
    let mut in_string = false;
    let mut pending_space = false;
    let operand = |c: char| c.is_alphanumeric() || matches!(c, '_' | ']' | ')' | '\'' | '"');
    for c in text.chars() {
        if in_string {
            out.push(c);
            in_string = c != '"';
            continue;
        }
        if c == ' ' || c == '\t' {
            pending_space = true;
            continue;
        }
        if pending_space && out.chars().last().is_some_and(operand) && (operand(c) || c == '(') {
            out.push(' ');
        }
        pending_space = false;
        in_string = c == '"';
        out.extend(c.to_uppercase());
    }
    out
}

#[cfg(test)]
mod tests {
    use super::relative_formula;

    #[test]
    fn filled_copies_are_equal() {
        assert_eq!(
            relative_formula("=B2*C2", 2, 4),
            relative_formula("b3 * c3", 3, 4)
        );
        assert_ne!(
            relative_formula("=B2*$C$1", 2, 4),
            relative_formula("=B3*C2", 3, 4)
        );
        assert_eq!(
            relative_formula("=SUM(A:A)", 1, 2).as_deref(),
            Some("SUM(C[-1]:C[-1])")
        );
        assert_eq!(
            relative_formula("=\"a  b\"&A1", 1, 1).as_deref(),
            Some("\"a  b\"&R[0]C[0]")
        );
        assert_eq!(relative_formula("=(", 1, 1), None);
    }
}
