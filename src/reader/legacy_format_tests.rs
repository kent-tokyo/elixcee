use super::*;

fn show(cell: Option<&SheetCell>) -> String {
    match cell {
        None => "-".into(),
        Some(SheetCell::Integer(v)) => format!("i{v}"),
        Some(SheetCell::Float(v)) => format!("f{v}"),
        Some(SheetCell::Str(v)) => format!("s{v}"),
        Some(SheetCell::Bool(v)) => format!("b{v}"),
        Some(SheetCell::Error(e)) => format!("e{}", e.as_str()),
    }
}

/// `tests/fixtures/legacy/sample.xls`: LibreOffice's BIFF8 export of an
/// openpyxl workbook (see tests/python/test_legacy_formats.py).
#[test]
fn reads_values_formulas_dates_merges_and_states_from_xls() {
    let sheets = read_workbook("tests/fixtures/legacy/sample.xls").unwrap();
    let names: Vec<&str> = sheets.iter().map(|s| s.name.as_str()).collect();
    assert_eq!(names, ["Data", "Hidden", "Empty"]);
    let data = &sheets[0];
    assert_eq!(show(data.cells.get(&(1, 1))), "sname");
    assert_eq!(show(data.cells.get(&(2, 2))), "i3");
    assert_eq!(show(data.cells.get(&(2, 3))), "f1.25");
    assert_eq!(show(data.cells.get(&(2, 5))), "btrue");
    assert_eq!(show(data.cells.get(&(4, 1))), "s総計");
    assert_eq!(show(data.cells.get(&(4, 5))), "e#DIV/0!");
    assert_eq!(show(data.cells.get(&(2, 4))), "i45306");
    // The workbook's own format codes (calamine reduced them to generic
    // ones).
    assert_eq!(
        data.cell_number_formats.get(&(2, 4)).map(String::as_str),
        Some("yyyy\\-mm\\-dd")
    );
    assert!(
        data.cell_number_formats
            .get(&(3, 4))
            .is_some_and(|code| crate::formula::is_date_format(code))
    );
    assert_eq!(
        data.formulas.get(&(4, 2)).map(String::as_str),
        Some("SUM(B2:B3)")
    );
    assert_eq!(data.merged_ranges, vec![((1, 7), (2, 8))]);
    assert_eq!(sheets[1].sheet_state.as_deref(), Some("hidden"));
    assert!(sheets[2].cells.is_empty());
}
