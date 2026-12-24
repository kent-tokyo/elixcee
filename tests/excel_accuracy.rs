//! Recalculates `compat/oracle-excel-mac/accuracy/accuracy-probe.xlsx` and
//! compares column Z with the values real Excel for Mac computed for the same
//! workbook (`excel-values.json`). The number of matching formulas must not
//! drop; raise [`FLOOR`] when a change makes more of them match.
use elixcee::{reader, types::Variant, vm::Vm};

const DIR: &str = "compat/oracle-excel-mac/accuracy";
const FLOOR: usize = 1305;

/// Rows Excel for Mac could not evaluate (`#NAME?`), so they are not evidence.
const SKIP: [u32; 8] = [511, 1206, 1208, 1218, 1258, 1259, 1260, 1261];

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

#[test]
fn formulas_matching_excel_do_not_decrease() {
    let path = format!("{DIR}/accuracy-probe.xlsx");
    let sheet = reader::read_workbook(&path).unwrap().remove(0).name;
    let mut vm = Vm::new();
    vm.load_workbook_file(&path).unwrap();
    vm.recalculate_all().unwrap();
    let cells = vm.get_sheet_cells(&sheet).unwrap();

    let json = std::fs::read_to_string(format!("{DIR}/excel-values.json")).unwrap();
    let excel: serde_json::Map<String, serde_json::Value> = serde_json::from_str(&json).unwrap();
    let mut total = 0;
    let mut mismatched = Vec::new();
    for (address, expected) in &excel {
        let row: u32 = address[1..].parse().unwrap();
        if SKIP.contains(&row) {
            continue;
        }
        total += 1;
        let got = cells.get(&(row, 26)).map(|cell| &cell.value);
        let (kind, want) = (
            expected["t"].as_str().unwrap(),
            expected["v"].as_str().unwrap(),
        );
        if !matches(got, kind, want) {
            mismatched.push(format!(
                "{address} ={} => {got:?}, Excel {want}",
                expected["f"].as_str().unwrap()
            ));
        }
    }
    let matched = total - mismatched.len();
    println!("{matched} of {total} formulas match Excel");
    assert!(
        matched >= FLOOR,
        "{matched} of {total} formulas match Excel, was {FLOOR}:\n{}",
        mismatched.join("\n")
    );
}
