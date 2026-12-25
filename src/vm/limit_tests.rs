//! Hostile macros and formulas must fail with an error before allocating
//! gigabytes.

use super::*;
use crate::parser::parse;

fn run(body: &str) -> Result<(), String> {
    let program = parse(&format!("Sub M()\n{body}\nEnd Sub\n")).unwrap();
    Vm::new().run_sub(&program, "m")
}

fn budget_error(body: &str, what: &str) {
    let error = run(body).unwrap_err();
    assert!(
        error.contains("BUDGET") && error.contains(what),
        "{body}: {error}"
    );
}

#[test]
fn oversized_strings_are_refused_before_they_are_built() {
    let grow = "x = String(4000, \"a\")\n";
    budget_error(
        &format!("{grow}x = Replace(x, \"a\", x)\nx = Replace(x, \"a\", x)"),
        "string size",
    );
    budget_error(
        "Dim a(100000)\nx = Join(a, String(1000000, \"b\"))",
        "string size",
    );
    budget_error("x = String(10000000, \"a\")\ny = x & x", "string size");
    budget_error("x = Space(100000000)", "string size");
}

#[test]
fn whole_sheet_ranges_are_refused_up_front() {
    budget_error("Cells.Value = 1", "cell limit");
    budget_error(
        "Range(\"A1:XFD1048576\").Formula = \"=ROW()\"",
        "cell limit",
    );
    budget_error("x = Range(\"A1:XFD1048576\").Value", "array element limit");
}

#[test]
fn sorting_whole_columns_reads_only_the_used_rows() {
    let program = parse(
        "Sub M()\nRange(\"A1\").Value = 2\nRange(\"A2\").Value = 1\n\
         Range(\"A1:C1048576\").Sort Key1:=Range(\"A1\")\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "m").unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(1));
}

#[test]
fn large_values_kept_in_containers_are_budgeted() {
    let keep = |store: &str| {
        let program = parse(&format!(
            "Sub M()\ns = String(100000, \"a\")\nDim c As New Collection\nDim a(100)\n\
             For i = 1 To 100\n{store}\nNext\nEnd Sub\n"
        ))
        .unwrap();
        let mut vm = Vm::new();
        vm.max_retained_bytes = Some(1_000_000);
        let error = vm.run_sub(&program, "m").expect_err(store);
        assert!(error.contains("stored data"), "{store}: {error}");
    };
    keep("c.Add s & i");
    keep("a(i) = s & i");
    keep("MsgBox s & i");
    keep("Cells(i, 1).Value = s & i");
}

#[test]
fn formula_text_and_arrays_are_bounded() {
    let value = |formula: &str| {
        let cells = CellMap::new();
        crate::formula::evaluate(&crate::formula::parse(formula).unwrap(), &cells).unwrap()
    };
    let too_long = Variant::Error(ExcelError::Value);
    assert_eq!(value("REPT(\"a\",2000000000)"), too_long);
    assert_eq!(value("REPT(\"a\",10000000)&REPT(\"a\",10000000)"), too_long);
    assert_eq!(
        value("TEXTJOIN(REPT(\"a\",32767),FALSE,SEQUENCE(1000000))"),
        too_long
    );
    assert_eq!(
        value("EXPAND(1,1048576,16384,1)"),
        Variant::Error(ExcelError::Num)
    );
}

#[test]
fn formula_functions_do_not_loop_on_huge_arguments() {
    let value = |formula: &str| {
        let cells = CellMap::new();
        crate::formula::evaluate(&crate::formula::parse(formula).unwrap(), &cells)
    };
    let started = std::time::Instant::now();
    for formula in [
        "COMBIN(1E15,5E14)",
        "COMBINA(1E15,5E14)",
        "PERMUT(1E15,5E14)",
        "BASE(1,2,2000000000)",
        "BINOM.DIST(1E15,2E15,0.5,TRUE)",
        "POISSON.DIST(1E15,1E15,TRUE)",
        "NEGBINOM.DIST(1E9,1E9,0.5,TRUE)",
        "HYPGEOM.DIST(1E9,2E9,2E9,4E9,TRUE)",
        "CUMIPMT(0.1,2000000000,1,1,2000000000,0)",
        "VDB(1000,1,2000000000,0,2000000000)",
        "DB(1000,1,2000000000,1999999999)",
        "DDB(1000,1,2000000000,1999999999)",
        "WORKDAY(1,2000000000)",
        "NETWORKDAYS(1,2000000000)",
        "SEARCH(REPT(\"*a\",100)&\"b\",REPT(\"a\",30000))",
        "SEARCH(\"a*b\",REPT(\"a\",30000))",
    ] {
        let _ = value(formula);
    }
    assert!(started.elapsed().as_secs() < 30);
}

#[test]
fn wildcard_search_finds_what_it_did() {
    let cells = CellMap::new();
    let value = |formula: &str| {
        crate::formula::evaluate(&crate::formula::parse(formula).unwrap(), &cells).ok()
    };
    for (formula, expected) in [
        ("SEARCH(\"a*c\",\"xxabbbc\")", Some(3)),
        ("SEARCH(\"a?c\",\"abaac\")", Some(3)),
        ("SEARCH(\"*c\",\"abc\")", Some(1)),
        ("SEARCH(\"c*\",\"abc\")", Some(3)),
        ("SEARCH(\"a*ab\",\"aaaaab\")", Some(1)),
        ("SEARCH(\"a*z\",\"abc\")", None),
    ] {
        assert_eq!(value(formula), expected.map(Variant::Integer), "{formula}");
    }
}

#[test]
fn recalculation_stops_at_the_deadline() {
    let mut vm = Vm::new();
    vm.set_cell_formula(1, 1, "=1+1").unwrap();
    vm.deadline = Some(std::time::Instant::now());
    let error = vm.recalculate_all().unwrap_err();
    assert!(error.contains("TIMEOUT"), "{error}");
}

fn formula(source: &str) -> Result<Variant, String> {
    let cells = CellMap::new();
    crate::formula::evaluate(&crate::formula::parse(source)?, &cells)
}

#[test]
fn long_reference_chains_do_not_overflow_the_stack() {
    let chain = format!("SUM(A1{})", ":A1".repeat(100_000));
    assert_eq!(formula(&chain), Ok(Variant::Integer(0)));
}

#[test]
fn oversized_formula_arrays_are_refused_before_they_are_built() {
    for source in [
        "MMULT(SEQUENCE(10000,1),SEQUENCE(1,10000))",
        "SEQUENCE(10000,1)*SEQUENCE(1,10000)",
        "WRAPROWS(SEQUENCE(3),1E15)",
        "WRAPCOLS(SEQUENCE(3),1E15)",
        "INDEX(A1:XFD1048576,0,0)",
        "TRANSPOSE(A1:XFD1048576)",
        "CHOOSECOLS(SEQUENCE(100000,2),SEQUENCE(1000))",
        "TEXTSPLIT(REPT(\"a,\",10000)&REPT(\"b;\",10000),\",\",\";\")",
    ] {
        let result = formula(source);
        assert!(matches!(result, Ok(Variant::Error(_)) | Err(_)), "{source}");
    }
    for source in [
        "MAP(SEQUENCE(100000),LAMBDA(a,SEQUENCE(100000)))",
        "SCAN(0,SEQUENCE(100000),LAMBDA(a,b,SEQUENCE(100000)))",
    ] {
        let error = formula(source).unwrap_err();
        assert!(error.contains("larger than"), "{source}: {error}");
    }
}

#[test]
fn many_array_arguments_are_refused() {
    let columns = ["A1:A1000000"; 11].join(",");
    for name in ["VSTACK", "HSTACK", "MODE.MULT"] {
        assert!(formula(&format!("{name}({columns})")).is_err(), "{name}");
    }
}
