//! Excel behaviours found by the 1.11.0 review: formulas from real workbooks
//! and four VBA business scenarios.

use elixcee::types::Variant;
use elixcee::vm::Vm;

const SOURCE: &str = r#"
Sub Formulas()
    Range("A1").Value = 5
    Range("B1").Formula = "=ROW(INDIRECT(""A7""))+COLUMN(INDIRECT(""C1""))"
    Range("B2").Formula = "=VLOOKUP(5,A1:A2,1.9,FALSE)"
    Range("B3").Formula = "=CELL(""adresse"",A1)"
    Range("B4").Formula = "=REPT(""ab"",20000)"
    Range("B5").Formula = "=IMREAL(""x"")"
    Range("B6").Formula = "=SUBSTITUTE(""a"",""a"",""b"",0)"
End Sub

Sub Types()
    Dim d As Date
    d = 46023
    Range("D1").Value = TypeName(d)
    Range("D2").Value = TypeName(CInt(1))
    Range("D3").Value = TypeName(CSng(1))
    Dim c As New Collection, inner As New Collection
    inner.Add 3
    c.Add inner
    Range("D4").Value = c(1)(1)
End Sub

Sub Lines()
    Dim r As Range, q As Range, s As String
    For Each r In Range("A1:B3").Rows
        s = s & r.Address & ";"
    Next
    Set q = Range("A1:B3")
    For Each r In q.Columns
        s = s & r.Address & ";"
    Next
    Range("E1").Value = s
End Sub
"#;

fn run(sub: &str, compat: bool) -> Vm {
    let program = elixcee::parser::parse(SOURCE).unwrap();
    let mut vm = Vm::new();
    vm.set_excel_compat(compat);
    vm.run_sub(&program, sub).unwrap();
    vm
}

fn text(s: &str) -> Variant {
    Variant::Str(s.into())
}

#[test]
fn formulas_follow_excel() {
    let vm = run("Formulas", false);
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(10));
    assert_eq!(vm.get_cell(2, 2), Variant::Integer(5));
    assert_eq!(vm.get_cell(3, 2), text("$A$1"));
    for row in [4, 6] {
        assert!(matches!(vm.get_cell(row, 2), Variant::Error(_)), "B{row}");
    }
    assert!(matches!(vm.get_cell(5, 2), Variant::Error(_)));
}

#[test]
fn type_names_follow_excel_in_compat_mode() {
    let vm = run("Types", true);
    for (row, want) in [(1, "Date"), (2, "Integer"), (3, "Single")] {
        assert_eq!(vm.get_cell(row, 4), text(want), "D{row}");
    }
    assert_eq!(vm.get_cell(4, 4), Variant::Integer(3));
    // The defaults are unchanged.
    let vm = run("Types", false);
    assert_eq!(vm.get_cell(1, 4), text("Long"));
    assert_eq!(vm.get_cell(2, 4), text("Long"));
}

#[test]
fn for_each_visits_whole_rows_and_columns() {
    let vm = run("Lines", false);
    assert_eq!(
        vm.get_cell(1, 5),
        text("$A$1:$B$1;$A$2:$B$2;$A$3:$B$3;$A$1:$A$3;$B$1:$B$3;")
    );
}
