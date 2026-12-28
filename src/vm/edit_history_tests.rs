//! Undo/redo of plain cell edits records only the cells an edit can change
//! (`EditHistoryEntry::Cells`) instead of a copy of the workbook, and still
//! restores exactly what the edit replaced.

use super::*;

fn last_undo_cells(vm: &Vm) -> Option<usize> {
    match vm.xl.edit_undo.last()? {
        EditHistoryEntry::Cells(delta) => Some(delta.cells.len()),
        EditHistoryEntry::Full(_) => None,
    }
}

fn filled(rows: u32) -> Vm {
    let mut vm = Vm::new();
    let grid: Vec<Vec<Variant>> = (1..=rows)
        .map(|r| {
            vec![
                Variant::Integer(i64::from(r)),
                Variant::Str(format!("t{r}").into()),
            ]
        })
        .collect();
    vm.write_rect("sheet1", (1, 1), &grid);
    vm
}

#[test]
fn a_single_cell_edit_records_one_cell_not_the_sheet() {
    let mut vm = filled(1000);
    vm.set_cell_value(5, 1, Variant::Str("new".into())).unwrap();
    assert_eq!(last_undo_cells(&vm), Some(1));
    vm.set_cell_formula(6, 1, "=1+1").unwrap();
    assert_eq!(last_undo_cells(&vm), Some(1));
}

#[test]
fn undo_and_redo_swap_a_value_edit_back_and_forth() {
    let mut vm = filled(3);
    vm.set_cell_value(2, 1, Variant::Float(2.5)).unwrap();
    vm.set_cell_value(9, 9, Variant::Integer(1)).unwrap();
    assert!(vm.undo_edit());
    assert!(
        !vm.cells().contains_key(&(9, 9)),
        "a new cell is removed again"
    );
    assert!(vm.undo_edit());
    assert_eq!(vm.get_cell(2, 1), Variant::Integer(2));
    assert!(vm.redo_edit());
    assert_eq!(vm.get_cell(2, 1), Variant::Float(2.5));
    assert!(vm.redo_edit());
    assert_eq!(vm.get_cell(9, 9), Variant::Integer(1));
    assert!(!vm.redo_edit());
}

#[test]
fn undo_of_an_input_recalculates_its_dependents() {
    let mut vm = Vm::new();
    vm.set_cell_value(1, 1, Variant::Integer(1)).unwrap();
    vm.set_cell_formula(1, 2, "=A1*2").unwrap();
    vm.recalculate_all().unwrap();
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(2));
    vm.set_cell_value(1, 1, Variant::Integer(5)).unwrap();
    vm.recalculate_all().unwrap();
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(10));
    assert!(vm.undo_edit());
    vm.recalculate_all().unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(1));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(2));
}

#[test]
fn undo_of_a_formula_edit_restores_the_formula_and_its_parse() {
    let mut vm = Vm::new();
    vm.set_cell_formula(1, 1, "=2+3").unwrap();
    vm.set_cell_value(1, 1, Variant::Integer(9)).unwrap();
    assert!(vm.undo_edit());
    assert_eq!(vm.cells()[&(1, 1)].formula.as_deref(), Some("=2+3"));
    vm.recalculate_all().unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(5));
}

#[test]
fn undo_restores_a_cleared_range() {
    let mut vm = filled(50);
    let area = Rect {
        start_row: 1,
        start_col: 1,
        end_row: 1_048_576,
        end_col: 16_384,
    };
    vm.clear_range_on_sheet("sheet1", area, true).unwrap();
    assert!(vm.cells().is_empty());
    assert_eq!(last_undo_cells(&vm), Some(100), "only occupied cells");
    assert!(vm.undo_edit());
    assert_eq!(vm.cells().len(), 100);
    assert_eq!(vm.get_cell(50, 2), Variant::Str("t50".into()));
}

#[test]
fn undo_restores_a_range_value_write() {
    let mut vm = filled(2);
    let area = Rect {
        start_row: 1,
        start_col: 2,
        end_row: 3,
        end_col: 2,
    };
    vm.set_scalar_range_on_sheet("sheet1", area, &Variant::Integer(0))
        .unwrap();
    assert_eq!(vm.get_cell(3, 2), Variant::Integer(0));
    assert!(vm.undo_edit());
    assert_eq!(vm.get_cell(1, 2), Variant::Str("t1".into()));
    assert!(!vm.cells().contains_key(&(3, 2)));
}

#[test]
fn undo_restores_a_write_rect() {
    let mut vm = filled(2);
    vm.write_rect(
        "sheet1",
        (2, 2),
        &[vec![Variant::Boolean(true), Variant::Boolean(false)]],
    );
    assert!(vm.undo_edit());
    assert_eq!(vm.get_cell(2, 2), Variant::Str("t2".into()));
    assert!(!vm.cells().contains_key(&(2, 3)));
}

#[test]
fn bounded_history_forgets_the_oldest_edit_not_the_newest() {
    let mut vm = Vm::new();
    for n in 0..(MAX_EDIT_HISTORY as i64 + 5) {
        vm.set_cell_value(1, 1, Variant::Integer(n)).unwrap();
    }
    assert_eq!(vm.xl.edit_undo.len(), MAX_EDIT_HISTORY);
    let last = MAX_EDIT_HISTORY as i64 + 4;
    assert!(vm.undo_edit());
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(last - 1));
    while vm.undo_edit() {}
    assert_eq!(
        vm.get_cell(1, 1),
        Variant::Integer(last - MAX_EDIT_HISTORY as i64)
    );
}

#[test]
fn a_transaction_is_still_one_full_snapshot() {
    let mut vm = filled(3);
    vm.begin_edit_transaction().unwrap();
    vm.set_cell_value(1, 1, Variant::Integer(100)).unwrap();
    vm.set_cell_value(2, 1, Variant::Integer(200)).unwrap();
    assert!(vm.commit_edit_transaction());
    assert_eq!(vm.xl.edit_undo.len(), 2, "write_rect + the transaction");
    assert_eq!(last_undo_cells(&vm), None);
    assert!(vm.undo_edit());
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(1));
    assert_eq!(vm.get_cell(2, 1), Variant::Integer(2));
}

/// Found by formal/tla/EditHistory.tla: an undo inside a transaction used to
/// survive the abort as a lost history entry.
#[test]
fn undo_and_redo_wait_for_the_transaction_to_end() {
    let mut vm = Vm::new();
    vm.set_cell_value(1, 1, Variant::Integer(1)).unwrap();
    vm.set_cell_value(1, 1, Variant::Integer(2)).unwrap();
    vm.begin_edit_transaction().unwrap();
    assert!(!vm.can_undo_edit());
    assert!(!vm.undo_edit());
    assert!(!vm.redo_edit());
    assert!(vm.abort_edit_transaction());
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(2));
    assert!(vm.undo_edit());
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(1));
    vm.begin_edit_transaction().unwrap();
    assert!(!vm.can_redo_edit());
    assert!(!vm.redo_edit());
    assert!(vm.abort_edit_transaction());
    assert!(vm.redo_edit());
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(2));
}
