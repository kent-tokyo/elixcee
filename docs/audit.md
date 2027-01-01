# Checking formulas and edits

Both checks read the workbook and change nothing. No formula is evaluated.

## audit

```text
elixcee audit <workbook> [--json]
```

Exit status is 0 with no findings, 1 with some and 2 if the file cannot be read.
Python: `vm.audit()`. Rust: `elixcee::analysis::audit(&vm)`.

| Code | Meaning |
|---|---|
| `ref_error` | The formula contains `#REF!`. |
| `inconsistent_formula` | The cells on both sides hold the same formula (relative to their own position); this one differs. Subtotals are not reported. |
| `hardcoded_value` | A typed number sits between two matching formulas. |
| `missing_formula` | An empty cell between two matching formulas, where the formula would have input. |
| `range_omits_adjacent` | A total stops right before, or starts right after, another number. Running totals, moving windows and totals split into sections are not reported. |

Apart from `ref_error`, these are usually but not always mistakes.
Formulas elixcee cannot parse (structured references, external links, some
defined names) are counted in `unparsed` and left out.

## Before a structural edit

```python
report = vm.analyze_structural_edit("insert_rows", 101, 5, sheet="Sales")
report["affected"]   # formulas that would be rewritten, before and after
report["warnings"]   # what would silently change meaning
```

| Warning | Meaning |
|---|---|
| `insert_at_range_edge` | The new rows or columns fall just outside a range that reads the ones next to them, so it will not include them. |
| `reference_deleted` | A formula or sheet-qualified name would get `#REF!`. |
| `range_shrunk` | A range would lose some of its rows or columns. |

`vm.analyze_sort(min_row, min_col, max_row, max_col)` warns about sorted
formulas that read another sorted row (`sort_reads_other_row`) and formulas
elsewhere that read particular rows (`sort_outside_reference`).

The idea of checking references against structural edits comes from
[Kale](https://arxiv.org/abs/2608.26345). elixcee implements it independently
and, unlike Kale, does not restrict what a formula may say.
