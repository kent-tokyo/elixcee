# `elixcee validate`

Checks an `.xlsx`/`.xlsm` package for the structural problems that make Excel
say *"We found a problem with some content … Do you want us to try to recover
as much as we can?"*, without needing Excel. Use it in CI on files your code
generates, whichever library wrote them.

```text
elixcee validate report.xlsx          # human-readable, exit 1 if any error
elixcee validate report.xlsx --json   # {"ok":..., "errors":N, "warnings":N, "findings":[...]}
```

```python
import elixcee

problems = [f for f in elixcee.validate("report.xlsx") if f["severity"] == "error"]
assert not problems, problems
```

Each finding has `severity` (`error` or `warning`), `part` (the package part,
e.g. `xl/worksheets/sheet1.xml`), a stable `code` and a `message`. Exit status:
0 with no errors (warnings allowed), 1 with errors, 2 when the file is not a
ZIP package. At most 20 findings of one code per part are listed, plus a count
of the rest.

A clean result rules out the problems below; it does not prove Excel opens the
file without a prompt. Checks were calibrated on Excel-, openpyxl-, XlsxWriter-
and elixcee-written files, which all come out clean.

## What is checked

| Area | Codes |
|---|---|
| ZIP | `zip-duplicate-part`, `zip-entry-unreadable` |
| XML | `xml-malformed` (tag nesting, quoting, entities, control characters, one root), `xml-encoding` |
| Content types | `content-types-missing`, `content-type-missing` (a part no Default/Override covers), `content-type-orphan` (Override for a missing part), `content-type-duplicate`, `content-type-wrong`, `content-type-bad-part-name` |
| Relationships | `relationships-missing`, `office-document-missing`, `relationship-target-missing`, `relationship-duplicate-id`, `relationship-incomplete`; warnings `relationships-orphan`, `relationships-misplaced` |
| Workbook | `sheet-name-invalid` (empty, > 31 characters, `[]:*?/\`, leading/trailing `'`, "History"), `sheet-name-duplicate` (case-insensitive), `sheet-id-invalid`, `sheet-id-duplicate`, `sheet-relationship-missing`, `no-sheets`, `no-visible-sheet`, `defined-name-invalid`, `defined-name-duplicate`, `defined-name-scope` |
| Worksheet | `worksheet-element-order` (children out of ECMA-376 order), `worksheet-element-repeated`, `sheet-data-missing`, `row-order`, `row-invalid`, `cell-order`, `cell-row-mismatch`, `cell-ref-invalid`, `cell-type-invalid`, `cell-value-invalid`, `shared-string-index`, `shared-strings-missing`, `style-index`, `merge-overlap`, `merge-ref-invalid`, `dxf-index` (a conditional format's `dxfId` past styles.xml's `<dxfs>`), `sheet-relationship-missing` (an `r:id` the sheet's rels do not define) |
| Tables | `table-id-duplicate`, `table-name-duplicate`, `table-name-invalid` (looks like a cell or R1C1 reference, bad characters), `table-overlap`, `table-ref-invalid`; warning `table-name-clash` |

To fix what `validate` finds, see [`elixcee repair`](repair.md).

Not checked yet: chart and drawing internals, pivot caches, VML, formulas,
style-sheet internals, and table header text versus `tableColumn` names.
