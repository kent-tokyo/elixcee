//! `elixcee diff` on two saved files: an inserted row is one difference, and
//! the rules that moved with it are not others.

use std::process::Command;

fn elixcee(args: &[&str]) -> std::process::Output {
    Command::new(env!("CARGO_BIN_EXE_elixcee"))
        .args(args)
        .output()
        .unwrap()
}

#[test]
fn an_inserted_row_and_changed_rules() {
    let dir = std::env::temp_dir().join(format!("elixcee-diff-{}", std::process::id()));
    std::fs::create_dir_all(&dir).unwrap();
    let path = |name: &str| dir.join(name).to_str().unwrap().to_string();
    let source = r#"
Sub Make()
    Dim i As Long
    For i = 1 To 6
        Cells(i, 1).Value = i
        Cells(i, 2).Formula = "=A" & i & "*2"
    Next
    Range("A2:A6").Validation.Add Type:=1, AlertStyle:=1, Operator:=1, Formula1:="1", Formula2:="9"
    Range("B2:B6").FormatConditions.Add Type:=1, Operator:=5, Formula1:="4"
End Sub

Sub Insert()
    Rows(3).Insert
    Cells(3, 1).Value = 99
End Sub

Sub Rules()
    Range("A2:A6").Validation.Delete
End Sub
"#;
    let macros = path("m.bas");
    std::fs::write(&macros, source).unwrap();
    let run = |sub: &str, input: Option<&str>, output: &str| {
        let mut args = vec![macros.as_str(), sub, "--output", output];
        if let Some(input) = input {
            args.extend(["--file", input]);
        }
        let result = elixcee(&args);
        assert!(result.status.success(), "{result:?}");
    };
    let (base, inserted, unruled) = (path("a.xlsx"), path("b.xlsx"), path("c.xlsx"));
    run("Make", None, &base);
    run("Insert", Some(&base), &inserted);
    run("Rules", Some(&base), &unruled);

    let diff = |a: &str, b: &str| String::from_utf8(elixcee(&["diff", a, b]).stdout).unwrap();
    assert_eq!(diff(&base, &base), "0 difference(s)\n");
    let moved = diff(&base, &inserted);
    assert!(moved.contains("row_inserted sheet1!3:"), "{moved}");
    assert!(moved.ends_with("1 difference(s)\n"), "{moved}");
    let rules = diff(&base, &unruled);
    assert!(rules.contains("data_validation sheet1!A2:A6:"), "{rules}");
    std::fs::remove_dir_all(&dir).unwrap();
}
