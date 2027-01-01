//! Behaviour of VBA paths that have a shortcut: `CurrentRegion`, `ReDim
//! Preserve`, `t = t & ...`, `Range.Replace`, ClearContents, Merge and the
//! `WorksheetFunction` lookups.

use elixcee::parser;
use elixcee::vm::Vm;
use elixcee_types::Variant;

fn run(body: &str) -> Result<Vm, String> {
    let program = parser::parse(&format!("Sub Main()\n{body}\nEnd Sub\n"))?;
    let mut vm = Vm::new();
    vm.run_sub(&program, "Main")?;
    Ok(vm)
}

fn text(vm: &Vm, row: u32, col: u32) -> String {
    match vm.get_cell(row, col) {
        Variant::Str(s) => s.to_string(),
        other => other.to_string(),
    }
}

#[test]
fn current_region_reaches_cells_touching_only_diagonally() {
    // B2 -> C3 -> D2 -> E1 are linked by corners; G1 is two columns away.
    let vm = run(
        "Range(\"B2\").Value = 1\nRange(\"C3\").Value = 1\nRange(\"D2\").Value = 1\n\
         Range(\"E1\").Value = 1\nRange(\"G1\").Value = 1\n\
         Range(\"A10\").Value = Range(\"B2\").CurrentRegion.Address\n\
         Range(\"A11\").Value = Range(\"H9\").CurrentRegion.Address",
    )
    .unwrap();
    assert_eq!(text(&vm, 10, 1), "$B$1:$E$3");
    assert_eq!(text(&vm, 11, 1), "$H$9");
}

#[test]
fn current_region_grows_back_up_after_growing_sideways() {
    // Down column A, across row 5, then up column B from row 5 to row 1.
    let vm = run(
        "Range(\"A1:A5\").Value = 1\nRange(\"B5\").Value = 1\nRange(\"C1:C5\").Value = 1\n\
         Range(\"E10\").Value = Range(\"A1\").CurrentRegion.Address",
    )
    .unwrap();
    assert_eq!(text(&vm, 10, 5), "$A$1:$C$5");
}

#[test]
fn redim_preserve_keeps_values_when_growing_and_shrinking() {
    let vm = run(
        "Dim a() As Variant\nFor i = 1 To 50\nReDim Preserve a(1 To i)\na(i) = i * 2\nNext i\n\
         Range(\"A1\").Value = a(50)\nReDim Preserve a(1 To 3)\nRange(\"A2\").Value = UBound(a)\n\
         ReDim Preserve a(1 To 5)\nRange(\"A3\").Value = a(3)\nRange(\"A4\").Value = IsEmpty(a(4))",
    )
    .unwrap();
    assert_eq!(text(&vm, 1, 1), "100");
    assert_eq!(text(&vm, 2, 1), "3");
    assert_eq!(text(&vm, 3, 1), "6");
    assert_eq!(text(&vm, 4, 1), "True");
}

#[test]
fn redim_preserve_cannot_move_the_lower_bound() {
    let error = run("Dim a() As Variant\nReDim a(1 To 3)\nReDim Preserve a(0 To 3)")
        .err()
        .unwrap();
    assert!(error.contains("Subscript out of range"), "{error}");
}

#[test]
fn appending_to_a_text_variable() {
    let vm = run(
        "Dim t As String\nDim u As String\nFor i = 1 To 30\nt = t & i & \";\"\nNext i\n\
         u = t\nt = t & \"end\" & Null & 1.5 & True\nRange(\"A1\").Value = Len(u)\n\
         Range(\"A2\").Value = Right(t, 14)\nt = t & t\nRange(\"A3\").Value = Len(t)\n\
         Range(\"A4\").Value = Right(u, 4)",
    )
    .unwrap();
    assert_eq!(text(&vm, 1, 1), "81");
    assert_eq!(text(&vm, 2, 1), ";30;end1.5True");
    assert_eq!(text(&vm, 3, 1), "182");
    assert_eq!(text(&vm, 4, 1), ";30;");
}

#[test]
fn appending_uses_the_text_read_before_the_right_side_runs() {
    let program = parser::parse(
        "Sub Main()\nDim t As String\nt = \"a long enough starting text\"\n\
         t = t & Grow(t)\nRange(\"A1\").Value = t\nEnd Sub\n\
         Function Grow(ByRef s As String) As String\ns = \"changed\"\nGrow = \"!\"\nEnd Function\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "Main").unwrap();
    assert_eq!(text(&vm, 1, 1), "a long enough starting text!");
}

#[test]
fn replace_clear_and_merge_stay_inside_their_area() {
    let vm = run(
        "Range(\"A1:C3\").Value = \"ab\"\nRange(\"A1:B3\").Replace \"a\", \"z\"\n\
         Range(\"B2\").ClearContents\nRange(\"A1:A2\").Merge",
    )
    .unwrap();
    assert_eq!(text(&vm, 1, 1), "zb");
    assert_eq!(text(&vm, 1, 3), "ab");
    assert_eq!(vm.get_cell(2, 2), Variant::Empty);
    assert_eq!(vm.get_cell(2, 1), Variant::Empty);
    assert_eq!(text(&vm, 3, 2), "zb");
}

#[test]
fn worksheet_functions_over_ranges_with_gaps() {
    let vm = run(
        "Range(\"A1\").Value = 5\nRange(\"A3\").Value = 7\nRange(\"B1\").Value = 1\n\
         Range(\"B3\").Value = 2\n\
         Range(\"D1\").Value = Application.WorksheetFunction.CountIf(Range(\"A1:A4\"), \">4\")\n\
         Range(\"D2\").Value = Application.WorksheetFunction.Match(7, Range(\"A1:A4\"), 0)\n\
         Range(\"D3\").Value = Application.WorksheetFunction.SumIf(Range(\"A1:A4\"), \">5\", Range(\"B1:B4\"))\n\
         Range(\"D4\").Value = Application.WorksheetFunction.CountA(Range(\"A1:B4\"))\n\
         Range(\"D5\").Value = Application.WorksheetFunction.Index(Range(\"A1:A4\"), 3)",
    )
    .unwrap();
    assert_eq!(text(&vm, 1, 4), "2");
    assert_eq!(text(&vm, 2, 4), "3");
    assert_eq!(text(&vm, 3, 4), "2");
    assert_eq!(text(&vm, 4, 4), "4");
    assert_eq!(text(&vm, 5, 4), "7");
}

#[test]
fn find_wraps_and_ignores_case_across_overlapping_areas() {
    let vm = run(
        "Range(\"A1\").Value = \"Alpha\"\nRange(\"A3\").Value = \"ALPHA\"\n\
         Range(\"C1\").Value = Range(\"A1:A3\").Find(\"alpha\").Address\n\
         Range(\"C2\").Value = Range(\"A1:A3,A1:A2\").Find(\"alp\", LookAt:=xlPart).Address",
    )
    .unwrap();
    assert_eq!(text(&vm, 1, 3), "$A$3");
    assert_eq!(text(&vm, 2, 3), "$A$3");
}

#[test]
fn inserting_and_deleting_rows_moves_values_and_formulas() {
    let vm = run(
        "For i = 1 To 6\nCells(i, 1).Value = i\nNext i\nRange(\"B6\").Formula = \"=A6*2\"\n\
         Rows(2).Insert\nRows(4).Delete\nRange(\"D1\").Value = Range(\"A3\").Value\n\
         Range(\"D2\").Value = Range(\"A4\").Value\nRange(\"D3\").Value = Range(\"B6\").Value",
    )
    .unwrap();
    assert_eq!(text(&vm, 1, 4), "2");
    assert_eq!(text(&vm, 2, 4), "4");
    assert_eq!(text(&vm, 3, 4), "12");
}

#[test]
fn recalculation_orders_range_readers_across_sheets() {
    let mut vm = run(
        "Worksheets.Add\nActiveSheet.Name = \"Data\"\nRange(\"A1\").Value = 2\n\
         Range(\"A2\").Formula = \"=A1*3\"\nRange(\"A3\").Formula = \"=SUM(A1:A2)\"\n\
         Worksheets(1).Activate\nRange(\"A1\").Formula = \"=SUM(Data!A1:A3)\"\n\
         Range(\"A2\").Formula = \"=SUMIF(Data!A1:A3,\"\">5\"\")\"",
    )
    .unwrap();
    vm.recalculate_all().unwrap();
    assert_eq!(text(&vm, 1, 1), "16");
    assert_eq!(text(&vm, 2, 1), "14");
}

#[test]
fn static_lists_and_a_bare_calculate() {
    let program = elixcee::parser::parse(
        "Sub Count()\n  Static a As Long, b As Long\n  a = a + 1\n  b = b + 2\n  \
         Cells(1, 1).Value = a\n  Cells(1, 2).Value = b\nEnd Sub\n\
         Sub Main()\n  Count\n  Count\n  Calculate\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = elixcee::vm::Vm::new();
    vm.run_sub(&program, "Main").unwrap();
    assert_eq!(vm.get_cell(1, 1), elixcee::types::Variant::Integer(2));
    assert_eq!(vm.get_cell(1, 2), elixcee::types::Variant::Integer(4));
    assert!(vm.skipped_statements().is_empty());
}

#[test]
fn a_currency_written_to_a_cell_reads_back_as_currency() {
    let program = elixcee::parser::parse(
        "Sub Main()\n  Dim c As Currency\n  c = 1234.5\n  Range(\"A1\").Value = c\n  \
         Cells(2, 1).Value = c\n  Cells(1, 2).Value = TypeName(Range(\"A1\").Value)\n  \
         Cells(2, 2).Value = TypeName(Cells(2, 1).Value)\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = elixcee::vm::Vm::new();
    vm.set_excel_compat(true);
    vm.run_sub(&program, "Main").unwrap();
    assert_eq!(text(&vm, 1, 2), "Currency");
    assert_eq!(text(&vm, 2, 2), "Currency");
}

#[test]
fn record_paths_reach_nested_arrays_and_write_back_byref() {
    let program = elixcee::parser::parse(
        "Const N = 2\nType Inner\n  v(3) As Long\n  n As Long\nEnd Type\n\
         Type Outer\n  items(1 To N) As Inner\n  one As Inner\nEnd Type\n\
         Sub Bump(x As Long)\n  x = x + 10\nEnd Sub\n\
         Sub Main()\n  Dim o As Outer\n  Dim arr(3) As Outer\n  o.items(2).v(1) = 1\n  \
         Bump o.items(2).v(1)\n  o.one.v(1) = 2\n  arr(1).items(2).n = 9\n  \
         Cells(1, 1).Value = o.items(2).v(1)\n  \
         Cells(1, 2).Value = o.one.v(1) + arr(1).items(2).n\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = elixcee::vm::Vm::new();
    vm.run_sub(&program, "Main").unwrap();
    assert_eq!(text(&vm, 1, 1), "11");
    assert_eq!(text(&vm, 1, 2), "11");
}

#[test]
fn goto_inside_loops_and_blocks_jumps() {
    let vm = run(
        "Dim s, n, i\nFor i = 1 To 5\nIf i = 2 Then GoTo skip\ns = s & i\nskip:\nNext\n\
         For i = 1 To 9\nIf i = 3 Then GoTo done\nn = n + 1\nNext\ndone:\n\
         Cells(1, 1).Value = s\nCells(1, 2).Value = n\nCells(1, 3).Value = i",
    )
    .unwrap();
    assert_eq!(text(&vm, 1, 1), "1345");
    assert_eq!(text(&vm, 1, 2), "2");
    assert_eq!(text(&vm, 1, 3), "3");
}

#[test]
fn hex_and_octal_literals_long_suffix_and_filter() {
    let vm = run(
        "Cells(1, 1).Value = &HFF\nCells(1, 2).Value = &HFFFF\nCells(1, 3).Value = &HFFFF&\n\
         Cells(1, 4).Value = &O17 + 200& * 200\n\
         Cells(1, 5).Value = Join(Filter(Array(\"apple\", \"banana\", \"grape\"), \"ap\"), \",\")",
    )
    .unwrap();
    for (col, want) in [
        (1, "255"),
        (2, "-1"),
        (3, "65535"),
        (4, "40015"),
        (5, "apple,grape"),
    ] {
        assert_eq!(text(&vm, 1, col), want);
    }
}

#[test]
fn a_parenthesized_argument_is_passed_by_value() {
    let program = elixcee::parser::parse(
        "Sub Inc(ByRef a As Long)\na = a + 1\nEnd Sub\n\
         Sub Main()\nn = 5\nInc n\nInc (n)\nCells(1, 1).Value = n\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = elixcee::vm::Vm::new();
    vm.run_sub(&program, "Main").unwrap();
    assert_eq!(text(&vm, 1, 1), "6");
}

#[test]
fn excel_compat_reads_assigned_text_and_typed_array_zeros_like_excel() {
    let program = elixcee::parser::parse(
        "Sub Main()\n  Dim a(2) As Long\n  Range(\"A1\").Value = a(1)\n  Erase a\n  \
         Range(\"A2\").Value = a(2)\n  Range(\"A3\").Value = 2\n  Range(\"A4\").Value = \"=A3*3\"\n  \
         Range(\"A5\").Value = \"01:00\"\n  Range(\"A6\").Value = \"March 2026\"\n  \
         Range(\"A7\").Value = Split(\"a-b\", \"-\")(1)\n  Range(\"A8\").Value = TypeName(never)\n\
         End Sub\n",
    )
    .unwrap();
    let mut vm = elixcee::vm::Vm::new();
    vm.set_excel_compat(true);
    vm.run_sub(&program, "Main").unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(0));
    assert_eq!(vm.get_cell(2, 1), Variant::Integer(0));
    vm.recalculate_all().unwrap();
    assert_eq!(text(&vm, 4, 1), "6");
    assert_eq!(text(&vm, 7, 1), "b");
    assert_eq!(text(&vm, 8, 1), "Empty");
    assert_eq!(vm.get_cell(6, 1), Variant::Date(46082));
}
