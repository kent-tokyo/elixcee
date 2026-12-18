#![no_main]

use libfuzzer_sys::fuzz_target;
use elixcee::CellMap;
use elixcee::vm::{CellContent, Variant};

fuzz_target!(|data: &[u8]| {
    // parse then evaluate — neither step must panic.
    if let Ok(s) = std::str::from_utf8(data) {
        if let Ok(expr) = elixcee::formula::parse(s) {
            // Provide a small fixed cell environment so cell references resolve.
            let mut cells = CellMap::new();
            for r in 1u32..=5 {
                for c in 1u32..=5 {
                    cells.insert(
                        (r, c),
                        CellContent {
                            formula: None,
                            value: Variant::Integer((r * c) as i64),
                        },
                    );
                }
            }
            let _ = elixcee::formula::evaluate(&expr, &cells);
        }
    }
});
