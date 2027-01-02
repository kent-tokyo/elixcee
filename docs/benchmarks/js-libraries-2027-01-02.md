# JavaScript libraries, 2027-01-02

A 10,000 × 20 sheet (half numbers, half strings), median of five runs, each in
its own process. Script: `scripts/bench-js-libraries.mjs`.
Node 22.24.0, Linux x86-64 cloud container (4 vCPU), SheetJS 0.20.3, ExcelJS
4.4.0, `@elixcee/xlsx` built from this repository. Compare rows with each other,
not with other reports.

| Library | read, ms | write, ms | written file, KiB |
|---|---:|---:|---:|
| @elixcee/xlsx | 830 | 780 | 939 |
| SheetJS | 779 | 551 | 2330 |
| ExcelJS | 656 | 1190 | 869 |

`@elixcee/xlsx` is not the fastest at either: ExcelJS reads this file faster and
SheetJS writes faster (with a much larger file).

## Number formatting, 200,000 calls, ms

Same machine. Values are date-like numbers.

| Format | SheetJS `SSF.format` | `SSF.format` | `SSF.formatBatch` |
|---|---:|---:|---:|
| `#,##0.00` | 292 | 447 | 318 |
| `yyyy-mm-dd` | 317 | 352 | 261 |
| `0.00%` | 377 | 398 | 284 |

## WASM size

Code and constant data of the module before `wasm-opt` (3.5 MB of it), by
`twiggy top` on a build with names kept:

| Part | Share |
|---|---:|
| Formulas and recalculation | 27% |
| Rust standard library and JS bindings | 19% |
| Constant data | 14% |
| Regular expressions (`regex`, `aho-corasick`) | 15% |
| Readers | 5% |
| ZIP and compression | 4% |
| Writer, bridge, number formats, VBA parser, other | 16% |

A build without calculation would drop the formula engine and most of the
regular expressions, an estimated 35–40%. It has not been built or measured.
