use super::*;
use calamine::{Reader, Xlsb, open_workbook};

/// Formulas that have a token form, as both readers give them back.
const FORMULAS: &[&str] = &[
    "A1+A2",
    "SUM(A1:A2,3)",
    "-A1^2",
    "(A1+2)*3%",
    "IF(A1>0,\"yes\",\"no\")",
    "IF(A1<>0,,1.5)",
    "ROUND($A$1/3,2)",
    "VLOOKUP(1,A1:B2,2,FALSE)",
    "SUMPRODUCT((A1:A2>0)*A1:A2)",
    "SUM(A:A)",
    "SUM($1:$2)",
    "'My Sheet'!A1&\"x\"",
    "SUM('My Sheet'!A1:B2)",
    "SUM('sheet1:My Sheet'!A1)",
    "IFERROR(1/0,#N/A)",
    "COUNTIFS(A1:A2,\">0\",B1:B2,\"<>\")",
    "SUM(A1:INDEX(A1:A2,2))",
    "TODAY()-1",
    "CONCATENATE(\"a\"\"b\",A1)",
    "EDATE(A1,1)",
];

fn workbook() -> Vm {
    let mut vm = Vm::new();
    let program = crate::parser::parse(concat!(
        "Sub M()\n",
        "Worksheets.Add(After:=Worksheets(1)).Name = \"My Sheet\"\n",
        "Range(\"A1\").Value = 7\n",
        "Worksheets.Add(After:=Worksheets(2)).Name = \"日本\"\n",
        "Worksheets(\"sheet1\").Activate\n",
        "Range(\"A1\").Value = 2\n",
        "Range(\"A2\").Value = 1.25\n",
        "Range(\"B1\").Value = \"text\"\n",
        "Range(\"B2\").Value = True\n",
        "Range(\"C1\").Value = 45000\n",
        "Range(\"C1\").NumberFormat = \"yyyy-mm-dd\"\n",
        "Range(\"C2\").Value = 0.5\n",
        "Range(\"C2\").NumberFormat = \"0.0%\"\n",
        "Range(\"AMJ3\").Value = \"far\"\n",
        "Range(\"E5:F6\").Merge\n",
        "End Sub\n",
    ))
    .unwrap();
    vm.run_sub(&program, "M").unwrap();
    // Set directly: the writer takes any formula text, calculable or not.
    let cells = vm.cells_mut();
    for (n, formula) in FORMULAS.iter().enumerate() {
        cells.insert((n as u32 + 1, 4), with_formula(formula));
    }
    // No token form: the value is kept.
    cells.insert((1, 7), with_formula("{1,2}"));
    vm.set_sheet_state("日本", vm::SheetState::Hidden).unwrap();
    vm
}

fn with_formula(formula: &str) -> vm::CellContent {
    vm::CellContent {
        formula: Some(format!("={formula}")),
        value: Variant::Integer(1),
    }
}

fn temporary(name: &str) -> String {
    std::env::temp_dir()
        .join(format!("elixcee-{}-{name}", std::process::id()))
        .to_string_lossy()
        .into_owned()
}

#[test]
fn xlsb_reads_back() {
    let vm = workbook();
    let path = temporary("binary.xlsb");
    save_workbook_impl(&vm, &path).unwrap();

    let sheets = crate::reader::read_workbook(&path).unwrap();
    let names: Vec<&str> = sheets.iter().map(|s| s.name.as_str()).collect();
    assert_eq!(names, ["sheet1", "My Sheet", "日本"]);
    let cells = &sheets[0].cells;
    use crate::reader::SheetCell;
    assert!(matches!(cells.get(&(1, 2)), Some(SheetCell::Str(s)) if s == "text"));
    assert!(matches!(cells.get(&(2, 2)), Some(SheetCell::Bool(true))));
    assert!(matches!(cells.get(&(3, 1024)), Some(SheetCell::Str(s)) if s == "far"));
    assert_eq!(sheets[0].merged_ranges, vec![((5, 5), (6, 6))]);
    for (n, formula) in FORMULAS.iter().enumerate() {
        let found = sheets[0].formulas.get(&(n as u32 + 1, 4));
        assert_eq!(found.map(String::as_str), Some(*formula), "row {}", n + 1);
    }
    assert!(!sheets[0].formulas.contains_key(&(1, 7)));

    let mut loaded = Vm::new();
    loaded.load_workbook_file(&path).unwrap();
    assert_eq!(
        loaded.sheet_cell_number_format("sheet1", 1, 3),
        Some("yyyy-mm-dd")
    );
    assert_eq!(
        loaded.sheet_cell_number_format("sheet1", 2, 3),
        Some("0.0%")
    );
    assert_eq!(
        loaded.sheet_states.get("日本").map(|s| s.as_str()),
        Some("hidden")
    );

    let mut oracle: Xlsb<_> = open_workbook(&path).unwrap();
    assert_eq!(oracle.sheet_names(), ["sheet1", "My Sheet", "日本"]);
    let range = oracle.worksheet_range("sheet1").unwrap();
    assert_eq!(range.get_value((0, 0)), Some(&calamine::Data::Float(2.0)));
    let formulas = oracle.worksheet_formula("sheet1").unwrap();
    assert_eq!(
        formulas.get_value((0, 3)).map(String::as_str),
        Some("A1+A2")
    );
    if std::env::var_os("KEEP_XLSB").is_none() {
        let _ = std::fs::remove_file(path);
    }
}
