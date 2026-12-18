//! The native `.xlsb` reader (`src/reader/xlsb.rs`) checked against calamine,
//! which elixcee used for `.xlsb` before and keeps as a test-only oracle.
//!
//! The fixtures in `tests/fixtures/xlsb/` are Excel-written workbooks from
//! calamine's test suite (MIT); see that folder's README.

use std::collections::HashMap;

use calamine::{Data, Reader, Xlsb, open_workbook};
use elixcee::reader::{SheetCell, read_workbook};

const FIXTURES: &[&str] = &[
    "any_sheets.xlsb",
    "date.xlsb",
    "date_1904.xlsb",
    "issues.xlsb",
    "merge_cells.xlsb",
    "shared_formulas.xlsb",
];

/// Cells inside an array formula's range other than its top-left cell:
/// calamine gives each the formula text, elixcee only the top-left cell (see
/// `array_formula_is_kept_on_its_top_left_cell_only`).
const ARRAY_FOLLOWERS: &[(&str, (u32, u32))] = &[
    ("shared_formulas.xlsb", (2, 6)),
    ("shared_formulas.xlsb", (3, 6)),
];

fn fixture(name: &str) -> String {
    format!("{}/tests/fixtures/xlsb/{name}", env!("CARGO_MANIFEST_DIR"))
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
        let mut theirs: Xlsb<_> = open_workbook(&path).unwrap();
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
                if ARRAY_FOLLOWERS.contains(&(*name, key)) {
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
fn sheet_states_merges_and_number_formats() {
    let sheets = read_workbook(&fixture("any_sheets.xlsb")).unwrap();
    let states: Vec<Option<&str>> = sheets.iter().map(|s| s.sheet_state.as_deref()).collect();
    assert_eq!(states, [None, Some("hidden"), Some("veryHidden")]);

    let sheets = read_workbook(&fixture("merge_cells.xlsb")).unwrap();
    assert_eq!(
        sheets[0].merged_ranges,
        [((1, 1), (1, 2)), ((2, 1), (4, 1)), ((2, 2), (4, 4))]
    );

    let sheets = read_workbook(&fixture("date.xlsb")).unwrap();
    let formats = &sheets[0].cell_number_formats;
    assert_eq!(
        formats.get(&(1, 1)).map(String::as_str),
        Some("yyyy\\-mm\\-dd")
    );
    assert_eq!(formats.get(&(3, 1)).map(String::as_str), Some("[hh]:mm:ss"));
    // A built-in format id resolves to its code.
    let sheets = read_workbook(&fixture("issues.xlsb")).unwrap();
    assert_eq!(
        sheets[0]
            .cell_number_formats
            .get(&(6, 1))
            .map(String::as_str),
        Some("m/d/yyyy")
    );
}

#[test]
fn array_formula_is_kept_on_its_top_left_cell_only() {
    // F1:F3 hold {=A1:A3*2}. Like `<f t="array">` in an .xlsx, only the
    // top-left cell carries the formula; calamine repeats it on every cell.
    let sheets = read_workbook(&fixture("shared_formulas.xlsb")).unwrap();
    let formulas = &sheets[0].formulas;
    assert_eq!(formulas.get(&(1, 6)).map(String::as_str), Some("A1:A3*2"));
    assert_eq!(formulas.get(&(2, 6)), None);
    assert_eq!(formulas.get(&(3, 6)), None);
}

#[test]
fn short_cell_records_are_read() {
    // SheetJS writes BrtShortRk/BrtShortSt/BrtShortBool/... records, which
    // leave out the column (calamine #832). They read as empty before.
    let sheets = read_workbook(&fixture("sheetjs_short_cells.xlsb")).unwrap();
    let cells = &sheets[0].cells;
    let cell = |r: u32, c: u32| cells.get(&(r, c)).map(|v| format!("{v:?}"));
    assert_eq!(cell(1, 2).as_deref(), Some("Str(\"Value\")"));
    assert_eq!(cell(2, 2).as_deref(), Some("Float(1.5)"));
    assert_eq!(cell(2, 3).as_deref(), Some("Bool(true)"));
    assert_eq!(cell(3, 3).as_deref(), Some("Bool(false)"));
    assert_eq!(cell(4, 2), None);
    assert_eq!(cell(4, 3).as_deref(), Some("Bool(true)"));
    assert_eq!(cell(5, 1).as_deref(), Some("Str(\"日本\")"));
    assert_eq!(cell(5, 2).as_deref(), Some("Float(-3.25)"));
}
