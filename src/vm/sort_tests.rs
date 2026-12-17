//! `Range.Sort` with several keys, `Header`, `MatchCase`, `Orientation`,
//! `DataOption`, on Range variables and `With` blocks, and the
//! `Worksheet.Sort` / `ListObject.Sort` object with `SortFields`.

use super::*;
use crate::parser;

fn run(body: &str) -> Vm {
    let code = format!("Sub MySub()\n{}\nEnd Sub\n", body);
    let prog = parser::parse(&code).unwrap_or_else(|e| panic!("parse failed: {e}\n{code}"));
    let mut vm = Vm::new();
    vm.run_sub(&prog, "mysub")
        .unwrap_or_else(|e| panic!("run failed: {e}\n{code}"));
    assert!(
        vm.skipped_statements().is_empty(),
        "skipped: {:?}",
        vm.skipped_statements()
    );
    vm
}

fn run_err(body: &str) -> String {
    let code = format!("Sub MySub()\n{}\nEnd Sub\n", body);
    let prog = parser::parse(&code).unwrap_or_else(|e| panic!("parse failed: {e}\n{code}"));
    let mut vm = Vm::new();
    vm.run_sub(&prog, "mysub").expect_err("expected an error")
}

/// Fills A1:C6 with a header row and five data rows.
const TABLE: &str = r#"
Range("A1").Value = "Name": Range("B1").Value = "Dept": Range("C1").Value = "Score"
Range("A2").Value = "Ito": Range("B2").Value = "Sales": Range("C2").Value = 70
Range("A3").Value = "Abe": Range("B3").Value = "Dev": Range("C3").Value = 90
Range("A4").Value = "Kato": Range("B4").Value = "Sales": Range("C4").Value = 85
Range("A5").Value = "Sato": Range("B5").Value = "Dev": Range("C5").Value = 60
Range("A6").Value = "Ueda": Range("B6").Value = "Sales": Range("C6").Value = 70
"#;

fn column(vm: &Vm, col: u32, rows: std::ops::RangeInclusive<u32>) -> Vec<String> {
    rows.map(|r| vba_to_str(&vm.get_cell(r, col))).collect()
}

fn row(vm: &Vm, r: u32, cols: std::ops::RangeInclusive<u32>) -> Vec<String> {
    cols.map(|c| vba_to_str(&vm.get_cell(r, c))).collect()
}

#[test]
fn range_sort_with_two_keys_and_header() {
    let vm = run(&format!(
        "{TABLE}Range(\"A1:C6\").Sort Key1:=Range(\"B1\"), Order1:=xlAscending, \
         Key2:=Range(\"C1\"), Order2:=xlDescending, Header:=xlYes"
    ));
    assert_eq!(
        column(&vm, 1, 1..=6),
        ["Name", "Abe", "Sato", "Kato", "Ito", "Ueda"]
    );
}

#[test]
fn range_sort_with_three_keys_breaks_ties_in_order() {
    let vm = run(&format!(
        "{TABLE}Range(\"A1:C6\").Sort Key1:=Range(\"B2\"), Key2:=Range(\"C2\"), \
         Key3:=Range(\"A2\"), Order3:=xlDescending, Header:=xlYes"
    ));
    assert_eq!(
        column(&vm, 1, 2..=6),
        ["Sato", "Abe", "Ueda", "Ito", "Kato"]
    );
}

#[test]
fn range_sort_positional_arguments() {
    // Key1, Order1, Key2, Type, Order2 by position.
    let vm = run(&format!(
        "{TABLE}Range(\"A2:C6\").Sort Range(\"B2\"), xlDescending, Range(\"C2\"), , xlAscending"
    ));
    assert_eq!(
        column(&vm, 1, 2..=6),
        ["Ito", "Ueda", "Kato", "Sato", "Abe"]
    );
}

#[test]
fn range_sort_on_a_range_variable_and_in_a_with_block() {
    let vm = run(&format!(
        "{TABLE}Dim r As Range\nSet r = Range(\"A1:C6\")\n\
         r.Sort Key1:=r.Columns(3), Order1:=xlDescending, Header:=xlYes"
    ));
    assert_eq!(column(&vm, 3, 2..=6), ["90", "85", "70", "70", "60"]);
    // Stable: equal scores keep their original order (Ito before Ueda).
    assert_eq!(column(&vm, 1, 4..=5), ["Ito", "Ueda"]);

    let vm = run(&format!(
        "{TABLE}With Range(\"A1:C6\")\n.Sort Key1:=.Cells(1, 1), Header:=xlYes\nEnd With"
    ));
    assert_eq!(
        column(&vm, 1, 2..=6),
        ["Abe", "Ito", "Kato", "Sato", "Ueda"]
    );

    let vm = run(&format!(
        "{TABLE}Dim ws As Worksheet\nSet ws = ActiveSheet\n\
         ws.Range(\"A1:C6\").Sort Key1:=ws.Range(\"C1\"), Header:=xlYes"
    ));
    assert_eq!(column(&vm, 3, 2..=6), ["60", "70", "70", "85", "90"]);
}

#[test]
fn range_sort_from_a_single_cell_sorts_its_current_region() {
    let vm = run(&format!(
        "{TABLE}Range(\"A1\").Sort Key1:=Range(\"A1\"), Header:=xlYes"
    ));
    assert_eq!(
        column(&vm, 1, 1..=6),
        ["Name", "Abe", "Ito", "Kato", "Sato", "Ueda"]
    );
}

#[test]
fn range_sort_header_guess() {
    let vm = run(&format!(
        "{TABLE}Range(\"A1:C6\").Sort Key1:=Range(\"C1\"), Header:=xlGuess"
    ));
    assert_eq!(
        column(&vm, 3, 1..=6),
        ["Score", "60", "70", "70", "85", "90"]
    );
}

#[test]
fn range_sort_left_to_right() {
    let vm = run(
        "Range(\"A1\").Value = \"c\": Range(\"B1\").Value = \"a\": Range(\"C1\").Value = \"b\"\n\
         Range(\"A2\").Value = 3: Range(\"B2\").Value = 1: Range(\"C2\").Value = 2\n\
         Range(\"A1:C2\").Sort Key1:=Range(\"A1\"), Order1:=xlAscending, Orientation:=xlLeftToRight",
    );
    assert_eq!(row(&vm, 1, 1..=3), ["a", "b", "c"]);
    assert_eq!(row(&vm, 2, 1..=3), ["1", "2", "3"]);

    // A header column stays put; xlSortRows is the same as xlLeftToRight.
    let vm = run(
        "Range(\"A1\").Value = \"key\": Range(\"B1\").Value = 9: Range(\"C1\").Value = 4\n\
         Range(\"A2\").Value = \"val\": Range(\"B2\").Value = \"x\": Range(\"C2\").Value = \"y\"\n\
         Range(\"A1:C2\").Sort Key1:=Range(\"B1\"), Header:=xlYes, Orientation:=xlSortRows",
    );
    assert_eq!(row(&vm, 1, 1..=3), ["key", "4", "9"]);
    assert_eq!(row(&vm, 2, 1..=3), ["val", "y", "x"]);
}

#[test]
fn excel_order_of_types_and_blanks() {
    let setup = "Range(\"A1\").Value = \"b\": Range(\"A2\").Value = True: Range(\"A4\").Value = 10\n\
                 Range(\"A5\").Value = \"A\": Range(\"A6\").Value = 2: Range(\"A7\").Value = False\n";
    let vm = run(&format!(
        "{setup}Range(\"A1:A7\").Sort Key1:=Range(\"A1\"), Order1:=xlAscending"
    ));
    assert_eq!(
        column(&vm, 1, 1..=7),
        ["2", "10", "A", "b", "False", "True", ""]
    );
    // Descending reverses the classes, but blanks still go last.
    let vm = run(&format!(
        "{setup}Range(\"A1:A7\").Sort Key1:=Range(\"A1\"), Order1:=xlDescending"
    ));
    assert_eq!(
        column(&vm, 1, 1..=7),
        ["True", "False", "b", "A", "10", "2", ""]
    );
}

#[test]
fn match_case_puts_lower_case_first() {
    let setup = "Range(\"A1\").Value = \"B\": Range(\"A2\").Value = \"a\": Range(\"A3\").Value = \"A\": Range(\"A4\").Value = \"b\"\n";
    let vm = run(&format!(
        "{setup}Range(\"A1:A4\").Sort Key1:=Range(\"A1\"), MatchCase:=True"
    ));
    assert_eq!(column(&vm, 1, 1..=4), ["a", "A", "b", "B"]);
    // Without MatchCase, equal letters keep their order.
    let vm = run(&format!("{setup}Range(\"A1:A4\").Sort Key1:=Range(\"A1\")"));
    assert_eq!(column(&vm, 1, 1..=4), ["a", "A", "B", "b"]);
}

#[test]
fn data_option_sorts_text_numbers_with_numbers() {
    let setup =
        "Range(\"A1\").Value = \"10\": Range(\"A2\").Value = 9: Range(\"A3\").Value = \"8\"\n";
    let vm = run(&format!(
        "{setup}Range(\"A1:A3\").Sort Key1:=Range(\"A1\"), DataOption1:=xlSortTextAsNumbers"
    ));
    assert_eq!(column(&vm, 1, 1..=3), ["8", "9", "10"]);
    let vm = run(&format!("{setup}Range(\"A1:A3\").Sort Key1:=Range(\"A1\")"));
    assert_eq!(column(&vm, 1, 1..=3), ["9", "10", "8"]);
}

#[test]
fn a_key_outside_the_range_is_an_error() {
    let err = run_err(&format!("{TABLE}Range(\"A1:B6\").Sort Key1:=Range(\"C1\")"));
    assert!(err.contains("sort reference is not valid"), "{err}");
}

#[test]
fn sort_respects_sheet_protection() {
    let err = run_err(&format!(
        "{TABLE}ActiveSheet.Protect\nRange(\"A1:C6\").Sort Key1:=Range(\"A1\"), Header:=xlYes"
    ));
    assert!(err.contains("protected"), "{err}");
}

#[test]
fn worksheet_sort_object_as_the_macro_recorder_writes_it() {
    let vm = run(&format!(
        "{TABLE}ActiveWorkbook.Worksheets(\"Sheet1\").Sort.SortFields.Clear\n\
         ActiveWorkbook.Worksheets(\"Sheet1\").Sort.SortFields.Add2 Key:=Range(\"B2:B6\"), \
         SortOn:=xlSortOnValues, Order:=xlDescending, DataOption:=xlSortNormal\n\
         ActiveWorkbook.Worksheets(\"Sheet1\").Sort.SortFields.Add Key:=Range(\"C2:C6\"), \
         SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal\n\
         With ActiveWorkbook.Worksheets(\"Sheet1\").Sort\n\
         .SetRange Range(\"A1:C6\")\n\
         .Header = xlYes\n\
         .MatchCase = False\n\
         .Orientation = xlTopToBottom\n\
         .SortMethod = xlPinYin\n\
         .Apply\n\
         End With"
    ));
    assert_eq!(
        column(&vm, 1, 1..=6),
        ["Name", "Ito", "Ueda", "Kato", "Sato", "Abe"]
    );
}

#[test]
fn worksheet_sort_object_through_variables_and_with() {
    let vm = run(&format!(
        "{TABLE}Dim ws As Worksheet\nSet ws = Worksheets(\"Sheet1\")\n\
         With ws.Sort\n\
         .SortFields.Clear\n\
         .SortFields.Add Key:=ws.Range(\"C1\"), Order:=xlDescending\n\
         .SetRange ws.Range(\"A1:C6\")\n\
         .Header = xlYes\n\
         .Apply\n\
         End With\n\
         n = ws.Sort.SortFields.Count\n\
         h = ws.Sort.Header"
    ));
    assert_eq!(column(&vm, 3, 2..=6), ["90", "85", "70", "70", "60"]);
    assert_eq!(vm.variables["n"], Variant::Integer(1));
    assert_eq!(vm.variables["h"], Variant::Integer(1));

    let vm = run(&format!(
        "{TABLE}With Worksheets(\"Sheet1\").Sort\n\
         .SortFields.Add Key:=Range(\"A2\"), Order:=xlDescending\n\
         .SetRange Range(\"A2:C6\")\n\
         .Apply\n\
         End With"
    ));
    assert_eq!(
        column(&vm, 1, 2..=6),
        ["Ueda", "Sato", "Kato", "Ito", "Abe"]
    );
}

#[test]
fn sort_fields_persist_until_cleared() {
    let vm = run(&format!(
        "{TABLE}ActiveSheet.Sort.SortFields.Add Key:=Range(\"C1\")\n\
         ActiveSheet.Sort.SortFields.Add Key:=Range(\"A1\")\n\
         a = ActiveSheet.Sort.SortFields.Count\n\
         ActiveSheet.Sort.SortFields.Clear\n\
         b = ActiveSheet.Sort.SortFields.Count"
    ));
    assert_eq!(vm.variables["a"], Variant::Integer(2));
    assert_eq!(vm.variables["b"], Variant::Integer(0));
}

#[test]
fn custom_order_and_left_to_right_sort_object() {
    let vm = run(
        "Range(\"A1\").Value = \"Low\": Range(\"A2\").Value = \"High\": Range(\"A3\").Value = \"Other\": Range(\"A4\").Value = \"Medium\"\n\
         With ActiveSheet.Sort\n\
         .SortFields.Add Key:=Range(\"A1:A4\"), Order:=xlAscending, CustomOrder:=\"High,Medium,Low\"\n\
         .SetRange Range(\"A1:A4\")\n\
         .Apply\n\
         End With",
    );
    assert_eq!(column(&vm, 1, 1..=4), ["High", "Medium", "Low", "Other"]);

    let vm = run(
        "Range(\"A1\").Value = 3: Range(\"B1\").Value = 1: Range(\"C1\").Value = 2\n\
         With ActiveSheet.Sort\n\
         .SortFields.Add Key:=Range(\"A1:C1\")\n\
         .SetRange Range(\"A1:C1\")\n\
         .Orientation = xlLeftToRight\n\
         .Apply\n\
         End With",
    );
    assert_eq!(row(&vm, 1, 1..=3), ["1", "2", "3"]);
}

#[test]
fn sort_object_errors_are_reported() {
    let err = run_err("ActiveSheet.Sort.SortFields.Add Key:=Range(\"A1\")\nActiveSheet.Sort.Apply");
    assert!(err.contains("SetRange"), "{err}");
    let err = run_err("ActiveSheet.Sort.SetRange Range(\"A1:A3\")\nActiveSheet.Sort.Apply");
    assert!(err.contains("SortFields.Add"), "{err}");
    let err =
        run_err("ActiveSheet.Sort.SortFields.Add Key:=Range(\"A1\"), SortOn:=xlSortOnCellColor");
    assert!(err.contains("cell color"), "{err}");
}

#[test]
fn list_object_sort_sorts_the_table_body() {
    let vm = run(&format!(
        "{TABLE}Dim lo As ListObject\n\
         Set lo = ActiveSheet.ListObjects.Add(xlSrcRange, Range(\"A1:C6\"), , xlYes)\n\
         lo.Name = \"Staff\"\n\
         With ActiveSheet.ListObjects(\"Staff\").Sort\n\
         .SortFields.Clear\n\
         .SortFields.Add2 Key:=Range(\"Staff[Score]\"), SortOn:=xlSortOnValues, Order:=xlDescending\n\
         .Header = xlYes\n\
         .Apply\n\
         End With"
    ));
    assert_eq!(
        column(&vm, 3, 1..=6),
        ["Score", "90", "85", "70", "70", "60"]
    );

    let vm = run(&format!(
        "{TABLE}Dim lo As ListObject\n\
         Set lo = ActiveSheet.ListObjects.Add(xlSrcRange, Range(\"A1:C6\"), , xlYes)\n\
         lo.Sort.SortFields.Add Key:=lo.ListColumns(\"Name\").Range, Order:=xlDescending\n\
         lo.Sort.Apply"
    ));
    assert_eq!(
        column(&vm, 1, 1..=6),
        ["Name", "Ueda", "Sato", "Kato", "Ito", "Abe"]
    );
}

#[test]
fn range_accepts_table_structured_references() {
    let vm = run(&format!(
        "{TABLE}ActiveSheet.ListObjects.Add(xlSrcRange, Range(\"A1:C6\"), , xlYes).Name = \"Staff\"\n\
         a = Range(\"Staff[Score]\").Address\n\
         b = Range(\"Staff[[#All],[Score]]\").Address\n\
         c = Range(\"Staff[#Headers]\").Address\n\
         d = Range(\"Staff\").Address\n\
         e = ActiveSheet.Range(\"Staff[[Dept]:[Score]]\").Address\n\
         f = Range(\"Staff[[#Data],[Name]]\").Rows.Count"
    ));
    assert_eq!(vm.variables["a"], Variant::Str("$C$2:$C$6".into()));
    assert_eq!(vm.variables["b"], Variant::Str("$C$1:$C$6".into()));
    assert_eq!(vm.variables["c"], Variant::Str("$A$1:$C$1".into()));
    assert_eq!(vm.variables["d"], Variant::Str("$A$2:$C$6".into()));
    assert_eq!(vm.variables["e"], Variant::Str("$B$2:$C$6".into()));
    assert_eq!(vm.variables["f"], Variant::Integer(5));
}

#[test]
fn formulas_move_with_their_rows() {
    let mut vm = run(
        "Range(\"A1\").Value = \"Item\": Range(\"B1\").Value = \"Qty\": Range(\"C1\").Value = \"Price\": Range(\"D1\").Value = \"Total\"\n\
         Range(\"A2\").Value = \"pen\": Range(\"B2\").Value = 3: Range(\"C2\").Value = 100: Range(\"D2\").Formula = \"=B2*C2*$F$1\"\n\
         Range(\"A3\").Value = \"ink\": Range(\"B3\").Value = 1: Range(\"C3\").Value = 500: Range(\"D3\").Formula = \"=B3*C3*$F$1\"\n\
         Range(\"A4\").Value = \"cap\": Range(\"B4\").Value = 2: Range(\"C4\").Value = 10: Range(\"D4\").Formula = \"=B4*C4*$F$1\"\n\
         Range(\"F1\").Value = 1\n\
         Range(\"D6\").Formula = \"=SUM(D2:D4)\"\n\
         Range(\"A1:D4\").Sort Key1:=Range(\"A1\"), Header:=xlYes",
    );
    let formula = |vm: &Vm, r: u32, c: u32| vm.cells().get(&(r, c)).and_then(|c| c.formula.clone());
    assert_eq!(column(&vm, 1, 2..=4), ["cap", "ink", "pen"]);
    assert_eq!(formula(&vm, 2, 4).as_deref(), Some("=B2*C2*$F$1"));
    assert_eq!(formula(&vm, 4, 4).as_deref(), Some("=B4*C4*$F$1"));
    assert_eq!(formula(&vm, 6, 4).as_deref(), Some("=SUM(D2:D4)"));
    vm.recalculate_all().unwrap();
    assert_eq!(column(&vm, 4, 2..=4), ["20", "500", "300"]);
    assert_eq!(vba_to_str(&vm.get_cell(6, 4)), "820");
}

#[test]
fn formulas_move_with_their_columns_in_a_left_to_right_sort() {
    let mut vm = run("Range(\"A1\").Value = 3: Range(\"B1\").Value = 1\n\
         Range(\"A2\").Value = 30: Range(\"B2\").Value = 10\n\
         Range(\"A3\").Formula = \"=A1+A2\": Range(\"B3\").Formula = \"=B1+B2\"\n\
         Range(\"A1:B3\").Sort Key1:=Range(\"A1\"), Orientation:=xlLeftToRight");
    let formula = |vm: &Vm, r: u32, c: u32| vm.cells().get(&(r, c)).and_then(|c| c.formula.clone());
    assert_eq!(row(&vm, 1, 1..=2), ["1", "3"]);
    assert_eq!(formula(&vm, 3, 1).as_deref(), Some("=A1+A2"));
    assert_eq!(formula(&vm, 3, 2).as_deref(), Some("=B1+B2"));
    vm.recalculate_all().unwrap();
    assert_eq!(row(&vm, 3, 1..=2), ["11", "33"]);
}
