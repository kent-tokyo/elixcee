//! The native `.xls` reader (`src/reader/xls.rs`) checked against calamine,
//! which elixcee used for `.xls` before and keeps as a test-only oracle.
//!
//! `tests/fixtures/xls/README.md` lists where each fixture comes from.

use std::collections::HashMap;

use calamine::{Data, Reader, Xls, open_workbook};
use elixcee::reader::{SheetCell, read_workbook};

const FIXTURES: &[&str] = &[
    "any_sheets.xls",
    "date.xls",
    "date_1904.xls",
    "issues.xls",
    "merge_cells.xls",
    "xls_wrong_decimals.xls",
    "rich.xls",
    "d1904.xls",
    "xlwt.xls",
    "biff5_write.xls",
    "biff5_formula_ptg_ref.xls",
    "as3xls_BIFF5.xls",
    "formula_sheet_names.xls",
];

/// Formulas where elixcee deliberately differs from calamine; each is
/// checked against the expected text in `formulas_calamine_gets_wrong`.
const KNOWN_DIFFERENCES: &[(&str, (u32, u32))] = &[
    // Array formula followers: only the top-left cell carries the formula.
    ("rich.xls", (2, 10)),
    ("rich.xls", (3, 10)),
    // A 3D span, a UDF-style call and a whole column.
    ("rich.xls", (7, 5)),
    ("rich.xls", (8, 5)),
    ("rich.xls", (11, 5)),
];

fn fixture(name: &str) -> String {
    format!("{}/tests/fixtures/xls/{name}", env!("CARGO_MANIFEST_DIR"))
}

/// A cell value in a form both readers can be compared in.
#[derive(Debug, PartialEq)]
enum Value {
    Number(f64),
    Text(String),
    Bool(bool),
    Error,
}

fn from_elixcee(cell: &SheetCell) -> Value {
    match cell {
        SheetCell::Integer(v) => Value::Number(*v as f64),
        SheetCell::Float(v) => Value::Number(*v),
        SheetCell::Str(s) => Value::Text(s.clone().into()),
        SheetCell::Bool(b) => Value::Bool(*b),
        SheetCell::Error(_) => Value::Error,
    }
}

fn from_calamine(data: &Data) -> Option<Value> {
    Some(match data {
        Data::Empty => return None,
        Data::Int(v) => Value::Number(*v as f64),
        Data::Float(v) => Value::Number(*v),
        Data::DateTime(v) => Value::Number(v.as_f64()),
        Data::String(s) | Data::DateTimeIso(s) | Data::DurationIso(s) => Value::Text(s.clone()),
        Data::Bool(b) => Value::Bool(*b),
        Data::Error(_) => Value::Error,
    })
}

#[test]
fn values_and_formulas_match_calamine() {
    for name in FIXTURES {
        let path = fixture(name);
        let ours = read_workbook(&path).unwrap_or_else(|e| panic!("{name}: {e}"));
        let mut theirs: Xls<_> = open_workbook(&path).unwrap();
        let worksheets: Vec<String> = theirs
            .sheets_metadata()
            .iter()
            .filter(|s| s.typ == calamine::SheetType::WorkSheet)
            .map(|s| s.name.clone())
            .collect();
        assert_eq!(
            ours.iter().map(|s| s.name.clone()).collect::<Vec<_>>(),
            worksheets,
            "{name}: sheet list"
        );
        for sheet in &ours {
            let range = theirs.worksheet_range(&sheet.name).unwrap();
            let (top, left) = range.start().unwrap_or((0, 0));
            let expected: HashMap<(u32, u32), Value> = range
                .used_cells()
                .filter_map(|(r, c, d)| {
                    from_calamine(d).map(|v| ((top + r as u32 + 1, left + c as u32 + 1), v))
                })
                .collect();
            let actual: HashMap<(u32, u32), Value> = sheet
                .cells
                .iter()
                .map(|(&k, v)| (k, from_elixcee(v)))
                .collect();
            assert_eq!(actual, expected, "{name} / {}: values", sheet.name);

            let formulas = theirs.worksheet_formula(&sheet.name).unwrap();
            let (ftop, fleft) = formulas.start().unwrap_or((0, 0));
            for (r, c, text) in formulas.used_cells() {
                if text.is_empty() {
                    continue;
                }
                let key = (ftop + r as u32 + 1, fleft + c as u32 + 1);
                if KNOWN_DIFFERENCES.contains(&(*name, key)) {
                    continue;
                }
                assert_eq!(
                    sheet.formulas.get(&key).map(String::as_str),
                    Some(text.trim_start_matches('=')),
                    "{name} / {}: formula at {key:?}",
                    sheet.name
                );
            }
        }
    }
}

#[test]
fn formulas_calamine_gets_wrong() {
    let sheets = read_workbook(&fixture("rich.xls")).unwrap();
    let main = &sheets[0];
    let formula = |row, col| main.formulas.get(&(row, col)).map(String::as_str);
    // {=G1:G3*2} on J1:J3 stays on J1, like <f t="array"> in an .xlsx.
    assert_eq!(formula(1, 10), Some("G1:G3*2"));
    assert_eq!(formula(2, 10), None);
    // calamine dropped the second sheet of the span: SUM(Hidden!A1:A1).
    assert_eq!(formula(7, 5), Some("SUM(Hidden:VeryHidden!A1:A1)"));
    // calamine wrote User(_xlfn.IFERROR,...).
    assert_eq!(formula(8, 5), Some("_xlfn.IFERROR(1/0,\"div\")"));
    // calamine wrote A$1:A$65536.
    assert_eq!(formula(11, 5), Some("SUM('My Data'!A:A)"));
    // Shared formulas resolve per cell.
    assert_eq!(formula(5, 8), Some("G5*10+$B$1"));
    // A defined name and a quoted sheet.
    assert_eq!(formula(13, 5), Some("Total*2"));
    assert_eq!(formula(3, 5), Some("VLOOKUP(5,'My Data'!A1:C30,2,FALSE)"));
}

#[test]
fn sheet_states_merges_number_formats_and_dates() {
    let sheets = read_workbook(&fixture("any_sheets.xls")).unwrap();
    let states: Vec<Option<&str>> = sheets.iter().map(|s| s.sheet_state.as_deref()).collect();
    assert_eq!(states, [None, Some("hidden"), Some("veryHidden")]);

    let sheets = read_workbook(&fixture("merge_cells.xls")).unwrap();
    assert_eq!(
        sheets[0].merged_ranges,
        [((1, 1), (1, 2)), ((2, 1), (4, 1)), ((2, 2), (4, 4))]
    );

    let sheets = read_workbook(&fixture("rich.xls")).unwrap();
    let formats = &sheets[0].cell_number_formats;
    assert_eq!(formats.get(&(4, 4)).map(String::as_str), Some("#,##0.00"));
    assert_eq!(formats.get(&(5, 4)).map(String::as_str), Some("0%"));
    // General is not reported, even where a writer defines it as a custom
    // format (LibreOffice does).
    assert_eq!(formats.get(&(1, 2)), None);
    assert!(
        formats
            .get(&(1, 4))
            .is_some_and(|code| code.contains("YY") || code.contains("yy"))
    );
}

#[test]
fn excel_95_workbook_values() {
    let sheets = read_workbook(&fixture("biff5_write.xls")).unwrap();
    assert_eq!(sheets.len(), 1);
    assert!(!sheets[0].cells.is_empty());
}

#[test]
fn excel_95_formulas() {
    let sheets = read_workbook(&fixture("as3xls_BIFF5.xls")).unwrap();
    let formula = |row, col| sheets[0].formulas.get(&(row, col)).map(String::as_str);
    assert_eq!(formula(1, 4), Some("5+15*SIN(15)"));
    assert_eq!(formula(2, 5), Some("A2*22+SIN(5)"));
}
