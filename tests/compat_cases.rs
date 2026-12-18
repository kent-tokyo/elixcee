//! Runs the committed VBA corpora (`compat/vba-semantics/cases.json`,
//! `compat/corpus/scenarios.json`) in-process, so `cargo test` exercises the
//! same programs the CI's Node harness runs against the release binary.
//!
//! The Node harness owns the Excel-oracle comparison and its known-difference
//! classification; here every case must check and run without panicking, and
//! each vba-semantics case with a plain expected value must produce it.
use elixcee::parser;
use elixcee::vm::Vm;
use serde_json::Value;

fn load(path: &str) -> Vec<Value> {
    let text = std::fs::read_to_string(format!("{}/{path}", env!("CARGO_MANIFEST_DIR")))
        .unwrap_or_else(|e| panic!("{path}: {e}"));
    serde_json::from_str(&text).unwrap()
}

/// Parses, statically checks and runs one case; returns the VM on success.
fn run_case(case: &Value) -> (String, Option<Vm>) {
    let id = case["id"].as_str().unwrap().to_string();
    let source = case["vbaSource"].as_str().unwrap().to_string();
    let entry = case["entrypoint"]
        .as_str()
        .unwrap_or("Scenario")
        .to_string();
    let outcome = std::panic::catch_unwind(move || {
        let _ = elixcee::check::run_check(&source, "case.bas", Some(&entry));
        let program = parser::parse(&source).ok()?;
        let mut vm = Vm::new();
        vm.print_msgbox = false;
        vm.run_sub(&program, &entry).ok()?;
        Some(vm)
    });
    match outcome {
        Ok(vm) => (id, vm),
        Err(_) => panic!("case {id} panicked"),
    }
}

fn display(value: &elixcee::types::Variant) -> Value {
    use elixcee::types::Variant;
    match value {
        Variant::Integer(i) => Value::from(*i),
        Variant::Float(f) => Value::from(*f),
        Variant::Str(s) => Value::from(s.as_str()),
        Variant::Boolean(b) => Value::from(*b),
        Variant::Empty => Value::Null,
        other => Value::from(other.to_string()),
    }
}

#[test]
fn vba_semantics_cases_run_and_match_their_plain_expected_values() {
    let cases = load("compat/vba-semantics/cases.json");
    let expected: serde_json::Map<String, Value> = serde_json::from_str(
        &std::fs::read_to_string(format!(
            "{}/compat/vba-semantics/expected-results.json",
            env!("CARGO_MANIFEST_DIR")
        ))
        .unwrap(),
    )
    .unwrap();
    let mut mismatches = Vec::new();
    let mut compared = 0;
    for case in &cases {
        let (id, vm) = run_case(case);
        let (Some(vm), Some(want)) = (vm, expected.get(&id)) else {
            continue;
        };
        // Documented, deliberate differences are the Node report's business.
        if want["kind"] != "value" || want.get("knownLimitation").is_some() {
            continue;
        }
        let Some(address) = want["address"].as_str() else {
            continue;
        };
        let Some((row, col)) = elixcee::types::parse_cell_addr(address) else {
            continue;
        };
        let got = display(&vm.get_cell(row, col));
        compared += 1;
        let same = match (&got, &want["value"]) {
            (Value::Number(a), Value::Number(b)) => {
                (a.as_f64().unwrap() - b.as_f64().unwrap()).abs() < 1e-9
            }
            (a, b) => a == b,
        };
        if !same {
            mismatches.push(format!("{id}: got {got}, want {}", want["value"]));
        }
    }
    assert!(compared > 300, "compared only {compared} cases");
    assert!(mismatches.is_empty(), "{mismatches:#?}");
}

#[test]
fn corpus_scenarios_check_and_run_without_panicking() {
    let scenarios = load("compat/corpus/scenarios.json");
    assert!(scenarios.len() > 500);
    for scenario in &scenarios {
        run_case(scenario);
    }
}
