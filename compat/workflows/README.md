# Business workflows

[`tests/business_workflows.rs`](../../tests/business_workflows.rs) runs seven
multi-step tasks (month-end close, sales rows, inventory lookups, payroll,
budget scenarios, a VBA report and multilingual sheets). Each builds its own
workbook, edits it, saves it, reads it back and checks the results, that
nothing was lost and that `audit` finds nothing. Run with
`cargo test --test business_workflows`.

The idea of measuring whole workflows rather than single functions follows
SpreadsheetBench 2; no tasks or data from it are used. These check elixcee
against expected values written here, not against Excel, and no language
model takes part.
