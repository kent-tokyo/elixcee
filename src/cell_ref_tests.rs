use super::{OpaqueWorksheetFragments, Vm, column_letters, write_xlsx_sheet, xlsx_cell_ref};
use crate::{
    types::Variant,
    vm::{Interval, SheetVisibility},
};
use std::collections::HashMap;

#[test]
fn flat_coordinate_sort_preserves_sparse_and_overlapping_row_metadata() {
    let mut vm = Vm::new();
    let name = vm.sheet_names()[0].clone();
    let key = name.to_lowercase();
    // Reverse insertion order, a column-name boundary, and Excel's far edge.
    for (r, c, value) in [(1_048_576, 16_384, 9), (3, 27, 27), (3, 1, 1)] {
        vm.write_rect(&name, (r, c), &[vec![Variant::Integer(value)]]);
    }
    vm.xl
        .cell_style_indices
        .insert(key.clone(), HashMap::from([((3, 2), 0), ((19, 26), 0)]));
    vm.xl
        .row_heights
        .insert(key.clone(), HashMap::from([(9, 20.0), (17, 30.5)]));
    vm.xl
        .row_styles
        .insert(key.clone(), HashMap::from([(9, 0), (15, 0)]));
    vm.xl.sheet_visibility.insert(
        key,
        SheetVisibility {
            hidden_rows: vec![Interval { start: 9, end: 11 }],
            hidden_columns: vec![],
        },
    );
    let mut xml = String::new();
    write_xlsx_sheet(
        &vm,
        &name,
        &mut HashMap::new(),
        &OpaqueWorksheetFragments::default(),
        None,
        None,
        None,
        &mut xml,
    )
    .unwrap();
    let data = xml
        .split_once("<sheetData>\n")
        .unwrap()
        .1
        .split_once("</sheetData>")
        .unwrap()
        .0;
    assert_eq!(
        data,
        concat!(
            "<row r=\"3\">\n<c r=\"A3\"><v>1</v></c>\n<c r=\"B3\" s=\"0\"/>\n<c r=\"AA3\"><v>27</v></c>\n</row>\n",
            "<row r=\"9\" customHeight=\"1\" ht=\"20\" s=\"0\" customFormat=\"1\" hidden=\"1\">\n</row>\n",
            "<row r=\"10\" hidden=\"1\">\n</row>\n<row r=\"11\" hidden=\"1\">\n</row>\n",
            "<row r=\"15\" s=\"0\" customFormat=\"1\">\n</row>\n",
            "<row r=\"17\" customHeight=\"1\" ht=\"30.5\">\n</row>\n",
            "<row r=\"19\">\n<c r=\"Z19\" s=\"0\"/>\n</row>\n",
            "<row r=\"1048576\">\n<c r=\"XFD1048576\"><v>9</v></c>\n</row>\n"
        )
    );
}

#[test]
fn stack_cell_reference_matches_existing_format_across_column_boundaries() {
    let mut buffer = [0; 17];
    for row in [0, 1, 9, 10, 99, 100, 1_048_576, u32::MAX] {
        for col in (0..=16_384).chain([u32::MAX]) {
            assert_eq!(
                xlsx_cell_ref(row, col, &mut buffer),
                format!("{}{row}", column_letters(col))
            );
        }
    }
    // Reuse after a maximal address must not leak the previous tail.
    assert_eq!(xlsx_cell_ref(1, 1, &mut buffer), "A1");
}
