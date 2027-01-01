//! References as Excel reads them: a single cell is a reference like a range,
//! and `INDIRECT` takes absolute addresses.

use elixcee::types::{ExcelError, Variant};
use elixcee::vm::Vm;

/// Puts `formulas` in column C over text, a logical value and a number.
fn column_c(formulas: &[&str]) -> Vec<Variant> {
    let writes: String = formulas
        .iter()
        .enumerate()
        .map(|(i, f)| {
            format!(
                "  Range(\"C{}\").Formula = \"{}\"\n",
                i + 1,
                f.replace('"', "\"\"")
            )
        })
        .collect();
    let source = format!(
        "Sub Main()\n  Range(\"B1\").Value = \"'TRUE\"\n  Range(\"B2\").Value = True\n  \
         Range(\"B3\").Value = \"'2.5\"\n  Range(\"B4\").Value = 2\n{writes}  Application.Calculate\nEnd Sub\n"
    );
    let program = elixcee::parser::parse(&source).unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "Main").unwrap();
    (1..=formulas.len() as u32)
        .map(|row| vm.get_cell(row, 3))
        .collect()
}

#[test]
fn text_and_logical_values_of_a_single_cell_are_left_out() {
    let got = column_c(&[
        "=SUM(B1,B4)",
        "=SUM(B2,B4)",
        "=MIN(B3,B4)",
        "=AVERAGE(B1,B4)",
        "=AND(B1,TRUE)",
        "=SUMSQ(B2,B4)",
        "=SUM(OFFSET(B3:B4,0,0,,1))",
        "=PRODUCT(D1:D4)",
    ]);
    let two = Variant::Integer(2);
    assert_eq!(got[0], two);
    assert_eq!(got[1], two);
    assert_eq!(got[2], two);
    assert_eq!(got[3], Variant::Float(2.0));
    assert_eq!(got[4], Variant::Boolean(true));
    assert_eq!(got[5], Variant::Integer(4));
    assert_eq!(got[6], two);
    assert_eq!(got[7], Variant::Integer(0));
}

#[test]
fn typed_arguments_are_still_converted() {
    let got = column_c(&[
        "=SUM(TRUE,\"3\")",
        "=SUMSQ(TRUE,TRUE,FALSE)",
        "=AND(\"true\",1)",
    ]);
    assert_eq!(got[0], Variant::Integer(4));
    assert_eq!(got[1], Variant::Integer(2));
    assert_eq!(got[2], Variant::Boolean(true));
}

#[test]
fn indirect_follows_an_address_made_by_address() {
    let got = column_c(&["=INDIRECT(ADDRESS(4,2))", "=INDIRECT(\"B$4\")"]);
    assert_eq!(got, [Variant::Integer(2), Variant::Integer(2)]);
}

#[test]
fn a_pair_with_a_non_number_is_left_out_of_both_sides() {
    let got = column_c(&["=SUMX2PY2(B1:B4,B1:B4)", "=SUMX2MY2(B1:B3,B1:B3)"]);
    assert_eq!(got[0], Variant::Integer(8));
    assert_eq!(got[1], Variant::Error(ExcelError::DivZero));
}

#[test]
fn subtotal_skips_subtotals_of_a_loaded_workbook() {
    let path = std::env::temp_dir().join(format!("elixcee-nested-{}.xlsx", std::process::id()));
    let mut vm = Vm::new();
    let program = elixcee::parser::parse(
        "Sub Main()\n  Range(\"A1\").Value = 2\n  Range(\"A2\").Formula = \"=SUBTOTAL(9,A1)\"\n  \
         Range(\"A3\").Formula = \"=SUBTOTAL(9,A1:A2)\"\nEnd Sub\n",
    )
    .unwrap();
    vm.run_sub(&program, "Main").unwrap();
    elixcee::save_workbook(&vm, path.to_str().unwrap()).unwrap();
    let mut loaded = Vm::new();
    loaded.load_workbook_file(path.to_str().unwrap()).unwrap();
    loaded.recalculate_all().unwrap();
    assert_eq!(loaded.get_cell(3, 1), Variant::Integer(2));
    let _ = std::fs::remove_file(path);
}
