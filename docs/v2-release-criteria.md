# Conditions for 2.0.0 (proposal)

2.0.0 is the release in which [Excel-compatible mode](excel-compat.md) becomes
the default. This page lists what must be true before it ships. It is a
proposal: dates and the open choices are the maintainer's.

## Conditions

1. **Excel-compatible mode is the default.** Every scenario recorded in Excel
   for Mac passes, except those whose reason is listed in
   `compat/oracle-excel-mac/vba_business.py` (`KNOWN`). The 1.x behaviour stays
   available with `set_excel_compat(False)` for the whole of 2.x.
2. **The public API is settled.** The breaking changes waiting for a major
   release are made together: `Variant` and other public enums that may grow are
   marked `#[non_exhaustive]`, and `cargo semver-checks` passes against 2.0.0
   for every later 2.x release.
3. **`Decimal` is decided.** `CDec` is an unknown function today. Either add a
   `Variant::Decimal` (which changes every exhaustive `match`, so it belongs in
   2.0) or record that it will not be added and document `CCur`/`CDbl`.
4. **No new unexplained difference.** The real-workbook results in
   `compat/realworld/` and the scenario suite show no regression from the last
   1.x release.
5. **A migration path exists.** 1.x users can find out what changes for their
   macros before upgrading (below).

## What changes for existing macros

Of 999 scenarios recorded in Excel, 270 give a different result from Excel with
the 1.x defaults and the same result in compatible mode. These are the results
that change in 2.0:

| Cause | Scenarios | What to do |
|---|---:|---|
| Text written to a cell is kept as text; Excel reads it as a number, date, boolean or error | 232 | To keep text such as `"007"`, set `NumberFormat = "@"` first |
| `TypeName` of integer expressions and of `Date` variables | 15 | Do not branch on `"Long"` where `Integer` can occur |
| A formula assigned through `.Value` is kept as text | 7 | Nothing, unless the literal `=` text is wanted |
| A new workbook's sheet is `sheet1`, not `Sheet1` | 3 | Compare names with `StrComp(..., vbTextCompare)` |
| Reading or writing a missing sheet or invalid address does not raise | 3 | Handle error 9 and 1004 |
| `Single` and `Currency` values keep extra digits | 2 | Round explicitly if the old digits matter |
| Other: binary string comparison without `Option Compare`, unassigned variables, `VarType` | 8 | Add `Option Compare Text` or use `StrComp` |

To see the differences for one macro, run it both ways:

```sh
elixcee report book.xlsm --macro Main --expect after.xlsm
elixcee report book.xlsm --macro Main --expect after.xlsm --excel-compat
```

See [Excel-compatible mode](excel-compat.md) for the full list of behaviours.
