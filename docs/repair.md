# `elixcee repair`

Rebuilds a damaged `.xlsx`/`.xlsm` into a new file that opens cleanly, and
lists every change it made. It works on files Excel refuses or offers to
"recover", files other libraries fail to load, and files that are not even a
readable ZIP any more (a download cut short, an attachment that lost its
end).

```text
elixcee repair broken.xlsx                    # writes broken.repaired.xlsx
elixcee repair broken.xlsx -o fixed.xlsx      # choose the output
elixcee repair broken.xlsx -o fixed.xlsx --force   # replace an existing output
elixcee repair broken.xlsx --json
```

```python
import elixcee

result = elixcee.repair("broken.xlsx", "fixed.xlsx")
print(result["ok"], result["errors_before"], result["errors"])
for action in result["actions"]:
    print(action["part"], action["code"], action["message"])
```

The input is never changed, and the output may not be the input. Exit
status: 0 when the result has no [`validate`](validate.md) errors, 1 when
some remain (the output is still written), 2 when nothing could be recovered
(not an `.xlsx`/`.xlsm` at all, an encrypted file, no workbook and no
worksheets) or the output could not be written.

`--json` prints `{"ok", "output", "errors_before", "errors", "actions": [{"part", "code", "message"}], "remaining": [validate findings]}`.
`errors_before` is `null` when the input was not a readable ZIP. At most 10
actions of one kind per part are listed, plus a count of the rest.

## What it does

Parts that need no change are copied byte for byte. Data that cannot be kept
is dropped and reported, never made up.

| Area | What happens | Action codes |
|---|---|---|
| ZIP | A missing or broken central directory: parts are recovered from their local headers. A truncated part keeps what decompresses. Duplicate parts, `\`-separated or invalid part names, and truncated binary parts (images) are handled. | `zip-rebuilt`, `zip-part-recovered`, `zip-part-truncated`, `zip-duplicate-dropped`, `part-renamed`, `part-dropped` |
| XML | A part that is not well-formed is re-read leniently: characters XML forbids are removed, a bare `&` is escaped, unquoted or duplicate attributes are fixed, tags left open or closed out of order are closed, a truncated tail is cut. Invalid UTF-8 is replaced. | `xml-repaired`, `encoding-fixed` |
| Relationships | Relationships to missing parts, without Id/Type/Target or with a repeated Id are removed; `.rels` parts with no source part are dropped. A missing `_rels/.rels` or workbook relationships part is rebuilt from the parts present, keeping the `r:id`s the sheets use. Styles, shared strings and theme parts that are present but unlinked are linked. | `relationship-removed`, `relationship-added`, `relationships-rebuilt` |
| Workbook | A missing workbook part is rebuilt from the worksheets. Sheets without a worksheet part are relinked or removed; invalid or duplicate sheet names are made valid (`a/b` → `a_b`, `Data (2)`); missing or duplicate `sheetId`s are renumbered; if every sheet is hidden the first is shown; defined names with no name, a duplicate or a missing sheet are removed and sheet-scoped names follow their sheet; an `activeTab` past the last sheet is reset. | `workbook-rebuilt`, `sheet-relinked`, `sheet-removed`, `sheet-added`, `sheet-renamed`, `sheet-id-renumbered`, `sheet-unhidden`, `defined-name-removed`, `defined-name-rescoped`, `view-fixed` |
| Content types | `[Content_Types].xml` is rebuilt when missing or unusable; otherwise duplicate entries and Overrides for missing parts are removed, wrong types for known parts are corrected and uncovered parts are added. | `content-types-rebuilt`, `content-type-removed`, `content-type-fixed`, `content-type-added` |
| Worksheets | Children are put back in schema order (repeats merged or dropped), rows and cells are sorted (duplicates merged, the later cell kept), invalid row and cell references are dropped, a cell inside the wrong row is moved, out-of-range style indexes are removed, cells pointing at a missing shared string become blank, non-numeric numbers become text, `true`/`false` booleans become `1`/`0`, overlapping or invalid merges are removed, conditional formats lose a missing `dxfId`, and elements that refer to missing relationships (drawings, table parts, hyperlinks) are removed. | `elements-reordered`, `element-merged`, `element-removed`, `element-added`, `rows-sorted`, `rows-merged`, `row-removed`, `cells-sorted`, `cell-moved`, `cell-removed`, `style-removed`, `value-cleared`, `value-fixed`, `cell-type-fixed`, `merge-removed`, `dxf-removed` |
| Tables | Duplicate table ids are renumbered, duplicate or invalid names become `TableN` (formulas using the old name need updating), and a table that overlaps another or has no valid range is removed (its cells stay). | `table-renumbered`, `table-renamed`, `table-removed` |

After each pass the result is checked with `validate`, and worksheet and
table problems it still finds are fixed, for up to five passes.

## Limits

- A sheet whose part is lost keeps its place only if its worksheet survives;
  a rebuilt workbook names sheets `Sheet1`, `Sheet2`, ... in part order.
- Only what `validate` checks is repaired inside sheets. Charts, drawings,
  pivot tables, VML and formulas are kept as they are.
- `.xls`, `.xlsb`, `.ods` and password-protected files are not repaired.
- Tested on Apache POI's 367 test spreadsheets, including its fuzzing and
  crash cases: no crashes, and the 50 files `validate` reports errors in all
  come out with none.
