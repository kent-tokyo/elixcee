//! Formulas that reach outside the workbook: functions that go to the network
//! or start programs, DDE links and references to other files. Text taken
//! from a cell or a web page can talk an assistant into writing one, so they
//! are refused unless the server was started with `--allow-external-formulas`.

use crate::ToolError;

const BLOCKED_FUNCTIONS: &[&str] = &[
    "WEBSERVICE",
    "IMAGE",
    "RTD",
    "CALL",
    "REGISTER",
    "REGISTER.ID",
    "EXEC",
    "IMPORTDATA",
    "IMPORTXML",
    "IMPORTHTML",
    "IMPORTRANGE",
    "IMPORTFEED",
];

/// Why `formula` (with or without its `=`) is not allowed, if it is not.
fn reason(formula: &str) -> Option<String> {
    let mut chars = formula.chars().peekable();
    let mut word = String::new();
    // The last character that was not part of the current word or a space.
    let mut before = '=';
    while let Some(c) = chars.next() {
        match c {
            // Text is data: skip it. A doubled quote stays inside.
            '"' => {
                while let Some(c) = chars.next() {
                    if c == '"' && chars.next_if_eq(&'"').is_none() {
                        break;
                    }
                }
                word.clear();
                before = '"';
            }
            // A quoted sheet name; `[` is only there for another file.
            '\'' => {
                while let Some(c) = chars.next() {
                    if c == '[' || c == '\\' || c == '/' {
                        return Some("references another workbook".into());
                    }
                    if c == '\'' && chars.next_if_eq(&'\'').is_none() {
                        break;
                    }
                }
                word.clear();
                before = '\'';
            }
            '|' => return Some("is a DDE link".into()),
            // `[Book.xlsx]Sheet1!A1`, as opposed to `Table1[Column]`.
            '[' if word.is_empty() && !matches!(before, ']' | '[' | ',') => {
                let rest: String = chars.clone().collect();
                if let Some((_, after)) = rest.split_once(']')
                    && let Some((sheet, _)) = after.split_once('!')
                    && sheet
                        .chars()
                        .all(|c| c.is_alphanumeric() || "_. ".contains(c))
                {
                    return Some("references another workbook".into());
                }
                before = '[';
            }
            '(' => {
                let name = word
                    .trim_start_matches("_xlfn.")
                    .trim_start_matches("_xlws.")
                    .to_ascii_uppercase();
                if BLOCKED_FUNCTIONS.contains(&name.as_str()) {
                    return Some(format!("calls {name}"));
                }
                word.clear();
                before = '(';
            }
            c if c.is_alphanumeric() || c == '_' || c == '.' => word.push(c),
            c if c.is_whitespace() => {}
            c => {
                word.clear();
                before = c;
            }
        }
    }
    None
}

/// Refuse `formula` unless external formulas are allowed.
pub(crate) fn check(formula: &str, allow: bool) -> Result<(), ToolError> {
    match reason(formula) {
        Some(why) if !allow => Err(format!(
            "the formula {why}, which is off by default; \
             the server must be started with --allow-external-formulas"
        )
        .into()),
        _ => Ok(()),
    }
}

#[cfg(test)]
mod tests {
    use super::reason;

    #[test]
    fn finds_external_formulas() {
        for formula in [
            "=WEBSERVICE(\"http://x\")",
            "=_xlfn.WEBSERVICE (A1)",
            "=1+rtd(\"a\",,\"b\")",
            "=cmd|'/c calc'!A1",
            "=[Book.xlsx]Sheet1!A1",
            "=SUM([1]Data!A1:B2)",
            "='C:\\x\\[b.xlsx]S'!A1",
            "=IMAGE(\"https://x/y.png\")",
        ] {
            assert!(reason(formula).is_some(), "{formula}");
        }
        for formula in [
            "=SUM(A1:B2)",
            "=\"WEBSERVICE(|\"",
            "=SUM(Table1[Amount])",
            "=Table1[@Qty]*2",
            "=Sales[[#This Row],[Qty]]",
            "='My Sheet'!A1",
            "=HYPERLINK(\"https://x\")",
            "=\"[a]b!\"&A1",
        ] {
            assert_eq!(reason(formula), None, "{formula}");
        }
    }
}
