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
