//! Repeated searches are answered from indexes. Each check searches twice or
//! more (the index is built on the second request) around an edit, and the
//! answer has to be what a fresh scan would give.

use elixcee::types::Variant;
use elixcee::vm::Vm;

fn run(body: &str) -> Vm {
    let source = format!(
        "Function At(what)\n  Dim r As Range\n  Set r = Range(\"A1:A200\").Find(what, LookAt:=xlWhole)\n  \
         If r Is Nothing Then At = 0 Else At = r.Row\nEnd Function\n\
         Sub Main()\n  Dim i As Long\n  For i = 1 To 200\n    Cells(i, 1).Value = \"K\" & i\n  Next\n{body}\nEnd Sub\n"
    );
    let program = elixcee::parser::parse(&source).unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "Main").unwrap();
    vm
}

fn column_b(vm: &Vm, rows: u32) -> Vec<Variant> {
    (1..=rows).map(|row| vm.get_cell(row, 2)).collect()
}

fn numbers(values: &[i64]) -> Vec<Variant> {
    values.iter().map(|&n| Variant::Integer(n)).collect()
}

#[test]
fn find_follows_edits_to_the_searched_range() {
    let vm = run(r#"
  Cells(1, 2).Value = At("K150")
  Cells(2, 2).Value = At("k150")
  Cells(10, 1).Value = "K150"
  Cells(3, 2).Value = At("K150")
  Cells(4, 2).Value = At("K150")
  Cells(10, 1).Value = "gone"
  Cells(5, 2).Value = At("K150")
  Cells(6, 2).Value = At("K150")
  Rows(1).Delete
  Cells(7, 2).Value = At("K150")
  Cells(8, 2).Value = At("K150")
  Rows(1).Insert
  Cells(9, 2).Value = At("K150")
  Cells(10, 2).Value = At("K150")
  Cells(150, 1).ClearContents
  Cells(11, 2).Value = At("K150")
  Cells(12, 2).Value = At("K150")
"#);
    // Column B moves with the rows: deleting row 1 lifts it, inserting
    // drops it back.
    let found = column_b(&vm, 12);
    assert_eq!(found[2..6], numbers(&[10, 10, 150, 150])[..]);
    assert_eq!(found[8..12], numbers(&[150, 150, 0, 0])[..]);
}

#[test]
fn find_after_and_previous_wrap_as_a_scan_does() {
    let vm = run(r#"
  Cells(5, 1).Value = "x"
  Cells(9, 1).Value = "x"
  Dim r As Range
  For i = 1 To 3
    Set r = Range("A1:A200").Find("x", LookAt:=xlWhole)
    Cells(1, 2).Value = r.Row
    Set r = Range("A1:A200").Find("x", After:=Range("A5"), LookAt:=xlWhole)
    Cells(2, 2).Value = r.Row
    Set r = Range("A1:A200").Find("x", After:=Range("A9"), LookAt:=xlWhole)
    Cells(3, 2).Value = r.Row
    Set r = Range("A1:A200").Find("x", LookAt:=xlWhole, SearchDirection:=xlPrevious)
    Cells(4, 2).Value = r.Row
    Set r = Range("A1:A200").Find("x", After:=Range("A9"), LookAt:=xlWhole, SearchDirection:=xlPrevious)
    Cells(5, 2).Value = r.Row
  Next
"#);
    assert_eq!(column_b(&vm, 5), numbers(&[5, 9, 5, 9, 5]));
}

#[test]
fn find_sees_new_formula_text() {
    let vm = run(r#"
  Dim r As Range
  Cells(3, 1).Formula = "=1+1"
  For i = 1 To 2
    Set r = Range("A1:A200").Find("=1+1", LookIn:=xlFormulas, LookAt:=xlWhole)
    If r Is Nothing Then Cells(i, 2).Value = 0 Else Cells(i, 2).Value = r.Row
  Next
  Cells(3, 1).Formula = "=2+2"
  Set r = Range("A1:A200").Find("=1+1", LookIn:=xlFormulas, LookAt:=xlWhole)
  If r Is Nothing Then Cells(3, 2).Value = 0 Else Cells(3, 2).Value = r.Row
  Set r = Range("A1:A200").Find("=2+2", LookIn:=xlFormulas, LookAt:=xlWhole)
  If r Is Nothing Then Cells(4, 2).Value = 0 Else Cells(4, 2).Value = r.Row
"#);
    assert_eq!(column_b(&vm, 4), numbers(&[3, 3, 0, 3]));
}

#[test]
fn match_follows_edits_and_row_changes() {
    let vm = run(r#"
  For i = 1 To 3
    Cells(i, 2).Formula = "=MATCH(""K150"",A1:A200,0)"
  Next
  Calculate
  Cells(4, 2).Value = Cells(1, 2).Value
  Cells(10, 1).Value = "K150"
  Calculate
  Cells(5, 2).Value = Cells(1, 2).Value
  Cells(10, 1).Value = "other"
  Calculate
  Cells(6, 2).Value = Cells(1, 2).Value
"#);
    assert_eq!(column_b(&vm, 6)[3..], numbers(&[150, 10, 150])[..]);
}

/// Random edits, each followed by indexed searches that must answer what a
/// loop over the cells answers.
#[test]
fn searches_match_a_loop_under_random_edits() {
    for seed in 0..12u64 {
        let mut state = seed.wrapping_mul(0x9E37_79B9_7F4A_7C15) + 1;
        let mut next = move |bound: u64| {
            state ^= state << 13;
            state ^= state >> 7;
            state ^= state << 17;
            state % bound
        };
        let mut body = String::from(
            "  For i = 1 To 100\n    Cells(i, 1).Value = \"k\" & (i Mod 6)\n    \
             Cells(i, 2).Value = i Mod 5\n  Next\n  bad = \"\"\n",
        );
        for step in 0..30 {
            let (r, key, v) = (next(90) + 1, next(6), next(5));
            let r2 = r + next(6);
            let edit = match next(9) {
                0 => format!("Cells({r}, 1).Value = \"k{key}\""),
                1 => format!("Cells({r}, 2).Value = {v}"),
                2 => format!("Range(\"A{r}:B{r2}\").ClearContents"),
                3 => format!("Rows({r}).Delete"),
                4 => format!("Rows({r}).Insert"),
                5 => format!("Range(\"A{r}:B{r}\").Copy Range(\"A{}\")", r2 + 1),
                6 => "Range(\"A1:B100\").Sort Key1:=Range(\"B1\"), Header:=xlNo".to_string(),
                7 => format!("Range(\"A{r}:B{r2}\").Delete Shift:=xlUp"),
                _ => format!(
                    "Range(\"A1:A100\").Replace What:=\"k{key}\", Replacement:=\"k0\", LookAt:=xlWhole"
                ),
            };
            body.push_str(&format!(
                r#"  {edit}
  n = 0: t = 0: first = 0: at = 0
  For i = 1 To 100
    If Cells(i, 1).Value = "k{key}" Then
      n = n + 1
      t = t + Cells(i, 2).Value
    End If
    If i > 1 And first = 0 Then
      If Cells(i, 1).Value = "k{key}" Then first = i
    End If
    If at = 0 And Not IsEmpty(Cells(i, 2).Value) Then
      If Cells(i, 2).Value = {v} Then at = i
    End If
  Next
  If first = 0 And Cells(1, 1).Value = "k{key}" Then first = 1
  found = 0
  Set c = Range("A1:A100").Find("k{key}", LookAt:=xlWhole)
  If Not c Is Nothing Then found = c.Row
  m = Application.Match({v}, Range("B1:B100"), 0)
  If IsError(m) Then m = 0
  If WorksheetFunction.CountIf(Range("A1:A100"), "k{key}") <> n Then bad = bad & "count@{step} "
  If WorksheetFunction.SumIf(Range("A1:A100"), "k{key}", Range("B1:B100")) <> t Then bad = bad & "sum@{step} "
  If found <> first Then bad = bad & "find@{step} "
  If m <> at Then bad = bad & "match@{step} "
"#
            ));
        }
        let source = format!("Sub Main()\n{body}  Range(\"J1\").Value = \"ok\" & bad\nEnd Sub\n");
        let program = elixcee::parser::parse(&source).unwrap();
        let mut vm = Vm::new();
        vm.run_sub(&program, "Main").unwrap();
        assert_eq!(vm.get_cell(1, 10), Variant::Str("ok".into()), "seed {seed}");
    }
}
