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

#[test]
fn enums_record_arrays_and_copy_fill() {
    let program = elixcee::parser::parse(
        r#"
Private Enum State
    Opened = 1
    Paid
    Voided = 10
    After
End Enum
Private Type Row
    Q As Long
End Type
Sub S()
    Dim items(1 To 2) As Row
    items(1).Q = 2
    items(2) = items(1)
    Range("A1").Value = Paid * 100 + After + items(2).Q
    Range("B1").Value = 7
    Range("B1").Copy Range("C1:C3")
    Dim outer As New Collection, inner As New Collection
    inner.Add 1
    outer.Add inner
    Range("D1").Value = outer(1).Count
    Range("E1").Value = TypeName(CByte(1) + CByte(2))
    Range("F1").Value = "Jan 31, 2027"
    Range("G1").Value = Format("ab", "@@@@")
End Sub
"#,
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.set_excel_compat(true);
    vm.run_sub(&program, "S").unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(213));
    assert_eq!(vm.get_cell(3, 3), Variant::Integer(7));
    assert_eq!(vm.get_cell(1, 4), Variant::Integer(1));
    assert_eq!(vm.get_cell(1, 5), Variant::Str("Byte".into()));
    assert_eq!(vm.get_cell(1, 6), Variant::Date(46418));
    assert_eq!(vm.get_cell(1, 7), Variant::Str("  ab".into()));
}
