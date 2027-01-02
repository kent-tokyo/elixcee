//! Excel compatibility: a cell formatted as Text keeps assigned strings.

use elixcee::types::Variant;
use elixcee::vm::Vm;

#[test]
fn text_formatted_cells_keep_strings() {
    let program = elixcee::parser::parse(
        r#"
Sub S()
    Range("A1,B2").NumberFormat = "@"
    Range("A1").Value = "001"
    Range("A1:B2").Value = "007"
    Range("B2").Value = "=1+1"
End Sub
"#,
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.set_excel_compat(true);
    vm.run_sub(&program, "S").unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Str("007".into()));
    assert_eq!(vm.get_cell(2, 2), Variant::Str("=1+1".into()));
    assert_eq!(vm.get_cell(1, 2), Variant::Float(7.0));
}

#[test]
fn financial_functions_and_radix_strings() {
    let program = elixcee::parser::parse(
        r#"
Sub S()
    Range("A1").Value = Round(Pmt(0.03 / 12, 60, -1000000), 2)
    Range("A2").Value = SLN(1000000, 100000, 5)
    Range("A3").Value = CLng("&H10") + CInt("&HFFFF")
End Sub
"#,
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "S").unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Float(17968.69));
    assert_eq!(vm.get_cell(2, 1), Variant::Float(180000.0));
    assert_eq!(vm.get_cell(3, 1), Variant::Integer(15));
}
