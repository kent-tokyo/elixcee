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
