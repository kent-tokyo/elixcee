//! Recalculates the probe workbooks in `compat/oracle-excel-mac/accuracy` and
//! compares column Z with the values real Excel for Mac computed for the same
//! workbook. The number of matching formulas must not drop; raise the floor
//! when a change makes more of them match.
use elixcee::{formula::FormulaLocale, reader, types::Variant, vm::Vm};

const DIR: &str = "compat/oracle-excel-mac/accuracy";

fn matches(got: Option<&Variant>, kind: &str, want: &str) -> bool {
    let number = match got {
        Some(Variant::Integer(n)) => Some(*n as f64),
        Some(Variant::Float(f)) => Some(*f),
        Some(Variant::Date(n)) => Some(*n as f64),
        _ => None,
    };
    match kind {
        "n" => number.is_some_and(|a| {
            let b: f64 = want.parse().unwrap();
            a == b || (a - b).abs() <= 1e-9 * a.abs().max(b.abs())
        }),
        "b" => matches!(got, Some(Variant::Boolean(a)) if *a == matches!(want, "1" | "TRUE")),
        "e" => matches!(got, Some(Variant::Error(e)) if e.as_str() == want),
        _ => match got {
            Some(Variant::Str(s)) => &**s == want,
            None | Some(Variant::Empty) => want.is_empty(),
            _ => false,
        },
    }
}

// The Ubuntu CI runner's libm produces a one-digit difference in this
// formatted complex result. Keep counting it as an Excel mismatch and require
// the installed Python wheel to agree with Rust on that runner.
fn known_libm_difference(workbook: &str, address: &str, got: Option<&Variant>, want: &str) -> bool {
    cfg!(all(target_os = "linux", target_env = "gnu"))
        && workbook == "accuracy-probe3.xlsx"
        && address == "Z2179"
        && want == "-6.58066304055116-7.58155274274655i"
        && matches!(got, Some(Variant::Str(s)) if s.as_str() == "-6.58066304055116-7.58155274274654i")
}

fn parity_value(value: &Variant) -> serde_json::Value {
    use serde_json::json;
    match value {
        Variant::Empty | Variant::Null => serde_json::Value::Null,
        Variant::Integer(value) | Variant::Date(value) => json!(value),
        Variant::Float(value) if value.is_finite() => json!(value),
        Variant::Float(value) => json!({"nonfinite": value.to_string()}),
        Variant::Boolean(value) => json!(value),
        Variant::Str(value) => json!(value.as_str()),
        Variant::Error(error) => json!({"error": error.as_str()}),
        Variant::Array(values) => json!(values.iter().map(parity_value).collect::<Vec<_>>()),
        other => panic!("Unexpected worksheet result for parity comparison: {other:?}"),
    }
}

/// Moves a 2026 date serial to the same day of the current year.
fn same_day_this_year(serial_2026: i64) -> i64 {
    let mut vm = Vm::new();
    let day = serial_2026 - 46022; // 46023 is 2026-01-01
    let program = elixcee::parser::parse(&format!(
        "Sub S()\nCells(1, 1).Value = CLng(DateSerial(Year(Date), 1, {day}))\nEnd Sub"
    ))
    .unwrap();
    vm.run_sub(&program, "S").unwrap();
    match vm.get_sheet_cells("Sheet1").unwrap()[&(1, 1)].value {
        Variant::Integer(n) => n,
        ref other => panic!("not a date serial: {other:?}"),
    }
}

/// Every formula of a probe that counts as evidence: its row, whether elixcee
/// agrees with Excel, and a line describing the difference.
fn compare(
    workbook: &str,
    values: &str,
    sheet: Option<&str>,
    skip: impl Fn(u32, &str, &str) -> bool,
) -> Vec<(u32, bool, String)> {
    let path = format!("{DIR}/{workbook}");
    let sheet = match sheet {
        Some(sheet) => sheet.to_string(),
        None => reader::read_workbook(&path).unwrap().remove(0).name,
    };
    let mut vm = Vm::new();
    vm.load_workbook_file(&path).unwrap();
    if std::env::var("ELIXCEE_ACCURACY_LOCALE").as_deref() == Ok("ja-JP") {
        vm.set_formula_locale(FormulaLocale::JaJp);
    }
    vm.recalculate_all().unwrap();
    let cells = vm.get_sheet_cells(&sheet).unwrap();

    let json = std::fs::read_to_string(format!("{DIR}/{values}")).unwrap();
    let excel: serde_json::Map<String, serde_json::Value> = serde_json::from_str(&json).unwrap();
    let known_mismatches: std::collections::HashSet<_> =
        include_str!("../compat/oracle-excel-mac/accuracy/known-mismatches.txt")
            .lines()
            .filter_map(|line| {
                let (file, address) = line.split_once(' ')?;
                (file == workbook).then_some(address)
            })
            .collect();
    let mut regressions = Vec::new();
    let emit_parity = std::env::var_os("ELIXCEE_EMIT_ACCURACY_PARITY").is_some();
    let mut results = Vec::new();
    for (address, expected) in &excel {
        let row: u32 = address[1..].parse().unwrap();
        let (formula, kind, want) = (
            expected["f"].as_str().unwrap(),
            expected["t"].as_str().unwrap(),
            expected["v"].as_str().unwrap(),
        );
        if skip(row, formula, want) {
            continue;
        }
        // Recorded in 2026: a date typed without a year is in the current one.
        let this_year;
        let want = match formula {
            "\"1/2\"+0" | "VALUE(\"Mar 5\")" => {
                this_year = same_day_this_year(want.parse().unwrap()).to_string();
                this_year.as_str()
            }
            _ => want,
        };
        let got = cells.get(&(row, 26)).map(|cell| &cell.value);
        let matched = matches(got, kind, want);
        let platform_difference = known_libm_difference(workbook, address, got, want);
        if !matched && !known_mismatches.contains(address.as_str()) && !platform_difference {
            regressions.push(format!("{address} ={formula}: {got:?}, Excel {want}"));
        }
        if emit_parity {
            let observation = serde_json::json!({
                "workbook": workbook,
                "sheet": sheet,
                "address": address,
                "value": got.map(parity_value),
                "matches_excel": matched,
                "known_platform_difference": platform_difference,
            });
            println!("ELIXCEE_PARITY {observation}");
        }
        results.push((
            row,
            matched,
            format!("{address} ={formula} => {got:?}, Excel {want}"),
        ));
    }
    assert!(
        regressions.is_empty(),
        "New Excel mismatches in {workbook}:\n{}",
        regressions.join("\n")
    );
    results.sort_by_key(|r| r.0);
    results
}

/// Asserts that at least `floor` of `results` match, listing the differences.
fn check(name: &str, results: &[(u32, bool, String)], floor: usize) {
    let matched = results.iter().filter(|r| r.1).count();
    println!(
        "{name}: {matched} of {} formulas match Excel",
        results.len()
    );
    let differences: Vec<&str> = results
        .iter()
        .filter(|r| !r.1)
        .map(|r| r.2.as_str())
        .collect();
    assert!(
        matched >= floor,
        "{name}: {matched} formulas match Excel, was {floor}:\n{}",
        differences.join("\n")
    );
}

#[test]
fn first_probe_does_not_regress() {
    // Rows Excel for Mac could not evaluate (`#NAME?`).
    const SKIP: [u32; 8] = [511, 1206, 1208, 1218, 1258, 1259, 1260, 1261];
    let results = compare(
        "accuracy-probe.xlsx",
        "excel-values.json",
        None,
        |row, _, _| SKIP.contains(&row),
    );
    check("probe 1", &results, 1343);
}

/// The second probe is split: odd rows are for fixing mismatches, even rows
/// are held out (never listed) to show how formulas nobody has looked at do.
#[test]
fn second_probe_does_not_regress() {
    let results = compare(
        "accuracy-probe2.xlsx",
        "excel-values2.json",
        Some("Data"),
        |_, formula, want| {
            // The Excel that computed the values does not have the newer
            // functions; `Stock` alone is not how the file names a table.
            (want == "#NAME?" && !formula.contains("NoSuchName"))
                || formula.contains("UNIQUE(")
                || formula == "ROWS(Stock)"
                || formula.starts_with("VLOOKUP(\"fig\",Stock,")
        },
    );
    let (fixing, held_out): (Vec<_>, Vec<_>) = results.into_iter().partition(|r| r.0 % 2 == 1);
    check("probe 2, odd rows", &fixing, 617);
    let held = held_out.iter().filter(|r| r.1).count();
    println!(
        "probe 2, even rows: {held} of {} formulas match Excel",
        held_out.len()
    );
}

#[test]
fn third_probe_does_not_regress() {
    let results = compare(
        "accuracy-probe3.xlsx",
        "excel-values3.json",
        Some("Data"),
        // Excel reads this literal as ...490; TEXTJOIN is missing there.
        |_, formula, want| want == "#NAME?" || formula.contains("4503599627370496"),
    );
    let (fixing, held_out): (Vec<_>, Vec<_>) = results.into_iter().partition(|r| r.0 % 2 == 1);
    check("probe 3, odd rows", &fixing, 1406);
    let held = held_out.iter().filter(|r| r.1).count();
    println!(
        "probe 3, even rows: {held} of {} formulas match Excel",
        held_out.len()
    );
}
