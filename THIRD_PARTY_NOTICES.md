# Third-party notices

`elixcee` (including `@elixcee/xlsx`) is MIT licensed — see [`docs/licensing.md`](docs/licensing.md)
for the full policy. This file records the third-party packages `@elixcee/xlsx`
(`packages/xlsx`) takes as **runtime** `dependencies`, as a conservative practice even
though neither package below ships an upstream `NOTICE` file (checked directly against
each package's published contents, not assumed) — meaning the Apache License 2.0 §4(d)
NOTICE-propagation obligation is not strictly triggered. Ordinary `devDependencies` used
only by `compat/` (the differential-testing harness, never shipped to `@elixcee/xlsx`
consumers) are not listed here; see `docs/licensing.md` for that broader inventory.

---

## ssf

- **Version used:** 0.11.2 (exact-pinned)
- **Package:** https://www.npmjs.com/package/ssf
- **License:** Apache License 2.0
- **Copyright:** Copyright (C) 2013-present SheetJS LLC
- **Used for:** the number-format ("Format Codes") evaluation engine backing
  `format_cell`, `sheet_to_csv`, and `sheet_to_txt`. Isolated behind
  `packages/xlsx/src/internal/ssf-adapter.cjs`, the only file that `require`s it — see
  `docs/xlsx-architecture.md`'s "SSF backend" decision for why this dependency exists and
  its intended-transitional status.

## frac

- **Version used:** 1.1.2 (resolved transitively via `ssf`'s own `~1.1.2` dependency)
- **Package:** https://www.npmjs.com/package/frac
- **License:** Apache License 2.0
- **Copyright:** Copyright (C) 2012-present SheetJS
- **Used for:** rational/fraction approximation, used internally by `ssf`'s `# ?/?`-style
  fraction format codes. Not `require`d directly by any file in this repository — it is
  `ssf`'s own dependency.

## calamine (data table and test fixtures)

- **Source:** https://github.com/tafia/calamine (crate version 0.39.0)
- **License:** MIT
- **Copyright:** Copyright (c) 2016 Johann Tuffe
- **Used for:** the worksheet function table in `src/reader/biff_ftab.rs` (function
  index to name and argument count, per [MS-XLS] 2.5.198.17) was taken from calamine's
  `FTAB`/`FTAB_ARGC`, and the `.xlsb` files in `tests/fixtures/xlsb/` and several `.xls`
  files in `tests/fixtures/xls/` come from its test suite. calamine itself is only a
  dev-dependency (the test oracle for elixcee's own readers).

> Permission is hereby granted, free of charge, to any person obtaining a copy of this
> software and associated documentation files (the "Software"), to deal in the Software
> without restriction, including without limitation the rights to use, copy, modify, merge,
> publish, distribute, sublicense, and/or sell copies of the Software, and to permit persons
> to whom the Software is furnished to do so, subject to the following conditions:
>
> The above copyright notice and this permission notice shall be included in all copies or
> substantial portions of the Software.
>
> THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR IMPLIED,
> INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY, FITNESS FOR A PARTICULAR
> PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE AUTHORS OR COPYRIGHT HOLDERS BE LIABLE
> FOR ANY CLAIM, DAMAGES OR OTHER LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR
> OTHERWISE, ARISING FROM, OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER
> DEALINGS IN THE SOFTWARE.

## Bessel function approximations

The Rust Bessel kernels in `src/formula/eval/bessel.rs` adapt published
approximations, with changes to scalar arithmetic and input handling for
elixcee. No runtime dependency is added.

- **DnaCalc** ([bf54f01ce949](https://github.com/DnaCalc/DnaCalc/tree/bf54f01ce949)).
  Copyright (c) 2026 DNA Kode, Inc. MIT (the same terms as calamine's, above).
- **SheetJS/bessel** ([2e23313](https://github.com/SheetJS/bessel/tree/2e2331329891dc5c16bda3461db0b9fe590ff2e9)).
  Copyright (C) 2013-present SheetJS. [Apache License 2.0](LICENSE-APACHE-2.0).
- **ITK** ([311b706](https://github.com/InsightSoftwareConsortium/ITK/tree/311b7060ef39e371f3cd209ec135284ff5fde735)),
  GaussianOperator recurrence. Copyright 1999–2019 Insight Software Consortium
  and Copyright 2020–present NumFOCUS. [Apache License 2.0](LICENSE-APACHE-2.0).

## ExcelDataReader (test fixture)

- **Source:** https://github.com/ExcelDataReader/ExcelDataReader
- **License:** MIT (the same terms as calamine's, above)
- **Copyright:** Copyright (c) 2014-2026 ExcelDataReader contributors
- **Used for:** `tests/fixtures/xls/as3xls_BIFF5.xls`, an Excel 5.0/95 workbook with
  formulas, from its test data. Not part of the published library.

---

Full license texts are available in each package's published npm tarball
(`node_modules/ssf/LICENSE`, `node_modules/frac/LICENSE` after `npm install`) and at
<https://www.apache.org/licenses/LICENSE-2.0>.

---

## numbers-parser (format reference)

- **Package:** https://pypi.org/project/numbers-parser/
- **License:** MIT, Copyright (C) 2021-present Jon Connell
- **Used for:** the field numbers and cell storage layout of Apple's `.numbers`
  format followed by `src/reader/numbers.rs`, and writing its test fixture. No code
  is included or linked.
