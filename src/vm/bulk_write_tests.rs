//! A large `write_rect` is not tracked cell by cell for the workbook-wide
//! incremental recalculation; the next recalculation rebuilds instead and
//! must still see every written value.

use super::*;

fn column_of_ones(rows: u32) -> Vec<Vec<Variant>> {
    (0..rows).map(|_| vec![Variant::Integer(1)]).collect()
}

#[test]
fn a_bulk_write_still_updates_formulas_on_other_sheets() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Data");
    vm.set_cell_formula(1, 1, "=SUM(Data!A1:A100000)").unwrap();
    vm.set_cell_formula(1, 2, "=Data!A70000*2").unwrap();
    vm.recalculate_all().unwrap();
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(0));

    vm.write_rect("data", (1, 1), &column_of_ones(70_000));
    assert!(!vm.workbook_formula_tracking_valid);
    vm.recalculate_all().unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(70_000));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(2));

    // A small write after it is tracked again, cell by cell.
    vm.write_rect("data", (70_000, 1), &[vec![Variant::Integer(5)]]);
    assert!(vm.workbook_formula_tracking_valid);
    vm.recalculate_all().unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(70_004));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(10));
}

/// Lookups reuse an index between calls, so every kind of write to the
/// looked-up range has to drop it.
#[test]
fn repeated_lookups_see_writes_made_between_them() {
    let code = "Sub Main()\n\
        Dim i As Long\n\
        For i = 1 To 200\n\
        Cells(i, 1).Value = i\n\
        Cells(i, 2).Value = i * 10\n\
        Next i\n\
        For i = 1 To 3\n\
        Cells(300, i).Value = Application.VLookup(150, Range(\"A1:B200\"), 2, False)\n\
        Next i\n\
        Cells(150, 2).Value = 7\n\
        Cells(301, 1).Value = Application.VLookup(150, Range(\"A1:B200\"), 2, False)\n\
        Cells(150, 1).Value = 999\n\
        Cells(302, 1).Value = IsError(Application.VLookup(150, Range(\"A1:B200\"), 2, False))\n\
        Rows(1).Delete\n\
        Cells(310, 1).Value = Application.Match(999, Range(\"A1:A200\"), 0)\n\
        Rows(1).Insert\n\
        Cells(304, 1).Value = Application.Match(999, Range(\"A1:A200\"), 0)\n\
        End Sub\n";
    let program = crate::parser::parse(code).unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "Main").unwrap();
    assert_eq!(vm.get_cell(300, 1), Variant::Integer(1500));
    assert_eq!(vm.get_cell(301, 1), Variant::Integer(7));
    assert_eq!(vm.get_cell(302, 1), Variant::Boolean(true));
    assert_eq!(vm.get_cell(311, 1), Variant::Integer(149));
    assert_eq!(vm.get_cell(304, 1), Variant::Integer(150));
}

/// A range given to `WorksheetFunction` follows Excel: blank cells and text
/// are not numbers.
#[test]
fn worksheet_functions_over_a_range_skip_blanks_and_text() {
    let code = "Sub Main()\n\
        Range(\"A1\").Value = 4\n\
        Range(\"A2\").Value = 8\n\
        Range(\"A4\").Value = \"x\"\n\
        Cells(1, 3).Value = Application.WorksheetFunction.Average(Range(\"A1:A10\"))\n\
        Cells(2, 3).Value = Application.WorksheetFunction.Min(Range(\"A1:A10\"))\n\
        Cells(3, 3).Value = Application.WorksheetFunction.Sum(Range(\"A1:A10\"), 3)\n\
        Cells(4, 3).Value = Application.WorksheetFunction.CountIf(Range(\"A1:A10\"), \">5\")\n\
        Cells(5, 3).Value = Application.WorksheetFunction.CountIf(Range(\"A1:A10\"), \">5\")\n\
        Cells(5, 1).Value = 9\n\
        Cells(6, 3).Value = Application.WorksheetFunction.CountIf(Range(\"A1:A10\"), \">5\")\n\
        End Sub\n";
    let program = crate::parser::parse(code).unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "Main").unwrap();
    let results: Vec<Variant> = (1..=6).map(|row| vm.get_cell(row, 3)).collect();
    assert_eq!(results, [6, 4, 15, 1, 1, 2].map(Variant::Integer));
}

#[test]
fn a_formula_using_a_one_cell_name_yields_a_number() {
    let code = "Sub Main()\n\
        ActiveWorkbook.Names.Add Name:=\"Rate\", RefersTo:=\"=Sheet1!$H$1\"\n\
        Range(\"H1\").Value = 2\n\
        Range(\"A1\").Value = 5\n\
        Range(\"D1\").Formula = \"=A1*Rate\"\n\
        Range(\"E1\").Value = Range(\"D1\").Value + 1\n\
        End Sub\n";
    let program = crate::parser::parse(code).unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "Main").unwrap();
    assert_eq!(vm.get_cell(1, 5), Variant::Integer(11));
}

/// Copying a whole row keeps only cells that hold something.
#[test]
fn copying_whole_rows_makes_no_blank_cells_and_clears_the_destination() {
    let code = "Sub Main()\n\
        Range(\"A1\").Value = 1\n\
        Range(\"C1\").Value = 3\n\
        Range(\"B5\").Value = \"old\"\n\
        Range(\"Z5\").Value = \"old\"\n\
        ActiveSheet.Rows(1).Copy ActiveSheet.Rows(5)\n\
        ActiveSheet.Columns(1).Copy ActiveSheet.Columns(8)\n\
        End Sub\n";
    let program = crate::parser::parse(code).unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "Main").unwrap();
    assert_eq!(vm.get_cell(5, 1), Variant::Integer(1));
    assert_eq!(vm.get_cell(5, 2), Variant::Empty);
    assert_eq!(vm.get_cell(5, 3), Variant::Integer(3));
    assert_eq!(vm.get_cell(5, 26), Variant::Empty);
    assert_eq!(vm.get_cell(5, 8), Variant::Integer(1));
    assert!(vm.cells().len() < 12, "{}", vm.cells().len());
}
