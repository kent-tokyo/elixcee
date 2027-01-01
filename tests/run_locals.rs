//! A procedure's locals do not carry over into the next run on the same `Vm`.

use elixcee::types::Variant;
use elixcee::vm::Vm;

const SOURCE: &str = r#"
Dim total As Long

Sub Main()
    Dim h
    Dim n As Long
    Static runs As Long
    Dim seen As Collection
    Cells(1, 1).Value = TypeName(h) & ":" & n & ":" & TypeName(seen)
    h = 5
    n = 7
    Set seen = New Collection
    runs = runs + 1
    total = total + 1
    Cells(1, 2).Value = runs
    Cells(1, 3).Value = total
End Sub
"#;

#[test]
fn locals_are_fresh_on_every_run_and_stay_readable_after_it() {
    let program = elixcee::parser::parse(SOURCE).unwrap();
    let mut vm = Vm::new();
    // A value the host put there itself is not a local of any run.
    vm.variables.insert("from_host".into(), Variant::Integer(3));
    vm.run_sub(&program, "Main").unwrap();
    let first = vm.get_cell(1, 1);
    assert_eq!(vm.variables.get("n"), Some(&Variant::Integer(7)));
    vm.run_sub(&program, "Main").unwrap();
    assert_eq!(vm.get_cell(1, 1), first);
    // `Static` and module-level variables are the ones that persist.
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(2));
    assert_eq!(vm.get_cell(1, 3), Variant::Integer(2));
    assert_eq!(vm.variables.get("from_host"), Some(&Variant::Integer(3)));
}
