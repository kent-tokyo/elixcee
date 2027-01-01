# Moving an openpyxl script to elixcee

`elixcee.openpyxl` provides the commonly used part of openpyxl's object API on
top of `elixcee.Vm`. For many scripts the change is one import line:

```python
import elixcee.openpyxl as openpyxl   # was: import openpyxl

wb = openpyxl.load_workbook("input.xlsx")
ws = wb["Data"]
ws["B2"] = 42
ws["C2"] = "=B2*2"            # a string starting with "=" is a formula
ws.append(["total", "=SUM(B2:B10)"])
ws.freeze_panes = "A2"
ws.column_dimensions["A"].width = 20
wb.calculate()                 # not in openpyxl: recalculate the formulas
wb.save("output.xlsx")
```

What you gain over openpyxl:

- **Formulas are calculated.** openpyxl only keeps the cached values Excel
  wrote last time. `wb.calculate()` recalculates supported formulas, so a file
  opened with `data_only=True` shows current results after your edits.
- **VBA can run.** `wb.vm.run(source, "Macro")` runs data-processing VBA
  headlessly against the same workbook.
- **Speed.** Opening, editing, saving and reopening a 10,000 × 10 sheet took
  20.5 ms against 763 ms with openpyxl, and a small file 5.0 ms against 9.1 ms
  ([1.11.0 report](benchmarks/release-1.11.0-2027-01-02.md#open-edit-save-and-reopen)).
  It also has separate [read and write times](benchmarks/release-1.11.0-2027-01-02.md#python-xlsx).
  These use elixcee's own API, not the `elixcee.openpyxl` layer.

## Supported surface

| openpyxl | elixcee.openpyxl |
|---|---|
| `Workbook()`, `load_workbook(path, data_only=, keep_links=, rich_text=)` | Yes. `read_only`/`keep_vba` are accepted; the VBA project of an `.xlsm` is always kept. `rich_text=True` returns `CellRichText` values |
| `wb.sheetnames`, `wb.active`, `wb["Name"]`, `in`, `len`, iteration | Yes |
| `wb.create_sheet(title, index)`, `wb.remove(ws)`, `del wb[name]`, `wb.copy_worksheet(ws)`, `wb.move_sheet` | Yes |
| `ws.title` (rename), `ws.sheet_state` | Yes. Setting `"hidden"`/`"veryHidden"` on `wb.active` raises `ValueError`, as Excel refuses it |
| `ws["A1"]`, `ws["A1:C3"]`, `ws["A"]`, `ws[1]`, `ws.cell(row, column, value)` | Yes |
| `cell.value`, `.row`, `.column`, `.column_letter`, `.coordinate`, `.offset()` | Yes |
| `cell.number_format`, `cell.is_date`, dates/times as values | Yes |
| `cell.hyperlink = "https://..."` or `"#Sheet2!A1"` | Write only |
| `cell.comment = Comment("text", "author")`, `cell.comment` | Yes (`elixcee.openpyxl.Comment`); other notes in a loaded file are kept byte for byte |
| `CellRichText`, `TextBlock`, `InlineFont` (`openpyxl.cell.rich_text`, `openpyxl.cell.text`) | Yes (`elixcee.openpyxl.CellRichText`, ...; `Vm.set_rich_text`/`get_rich_text`). `InlineFont.color` reads back as an ARGB string, not a `Color` object. In a loaded file, rich text is matched to cells by its text |
| `ws.append`, `ws.iter_rows/iter_cols(values_only=)`, `ws.values`, `ws.rows` | Yes |
| `ws.max_row`, `ws.max_column`, `ws.min_row`, `ws.dimensions` | Yes. Empty merged cells are not counted |
| `ws.insert_rows/delete_rows/insert_cols/delete_cols` | Yes, with formula references updated |
| `ws.merge_cells/unmerge_cells`, `ws.merged_cells` | Yes |
| `ws.freeze_panes`, `column_dimensions[..].width/hidden`, `row_dimensions[..].height/hidden` | Yes |
| `ws.row_dimensions.group(2, 5, outline_level=1, hidden=True)`, `ws.column_dimensions.group("B", "D")`, `.outline_level` | Yes. A hidden group also marks the next row/column collapsed, as Excel does |
| `ws.page_setup.orientation/paperSize/scale/fitToWidth/fitToHeight/firstPageNumber/pageOrder`, `ws.sheet_properties.pageSetUpPr.fitToPage` | Yes. Setting `fitToWidth`/`fitToHeight` also turns fit-to-page on |
| `ws.page_margins` (attributes, or `= PageMargins(...)`), `ws.print_options` | Yes |
| `ws.oddHeader/oddFooter.left/center/right.text`, `ws.header_footer.oddHeader...` | Yes (text with Excel codes; `size`/`font`/`color` are ignored, put `&"Arial,Bold"&14` in the text). Even/first-page headers of a loaded file are kept |
| `ws.print_area`, `ws.print_title_rows`, `ws.print_title_cols` | Yes |
| `ws.sheet_properties.tabColor` | Yes (hex string; read back as `"AARRGGBB"`) |
| `wb.defined_names[name] = DefinedName(name, attr_text=...)`, `.add()`, `del`, `ws.defined_names` | Yes (`elixcee.openpyxl.DefinedName`, also `workbook.defined_name.DefinedName`). `ws.defined_names` lists only names added in this session |
| `ws.protection.sheet/password/formatCells/...`, `ws.protection = SheetProtection(...)`, `enable()`/`disable()` | Yes. Set `sheet = True` before the other flags: while the sheet is unprotected the flags are not kept |
| `wb.security = WorkbookProtection(workbookPassword=, lockStructure=, lockWindows=)` | Yes (`elixcee.openpyxl.WorkbookProtection`, also `workbook.protection.WorkbookProtection`) |
| `wb.properties.creator/title/subject/keywords/created/modified/...` | Yes. `modified` is not stamped automatically on save |
| `ws.sheet_view.zoomScale/showGridLines/showRowColHeaders/showZeros/rightToLeft` | Yes |
| `ws.row_breaks.append(Break(id=10))`, `ws.col_breaks`, `ws.page_breaks` | Yes (`elixcee.openpyxl.Break`, also `worksheet.pagebreak.Break`) |
| `get_column_letter`, `column_index_from_string` | Yes (in `elixcee.openpyxl`) |
| `openpyxl.utils` (`cell`, `datetime`, `dataframe`, `exceptions`), `formula.Tokenizer`, `formula.translate.Translator`, `worksheet.cell_range.CellRange` | Yes (same paths under `elixcee.openpyxl`) |
| `ws.move_range(..., translate=)`, `del ws["A1"]`, `cell.data_type`, `cell.has_style`, `wb.epoch`, `DefinedName.destinations` | Yes. `wb.epoch` is read-only. `move_range` does not move comments or hyperlinks |
| `ws.auto_filter.ref`, `.add_filter_column()`, `.filterColumn` | Yes for value filters |
| `cell.font/fill/border/alignment/protection`, `Font`, `PatternFill`, `Border`, `Side`, `Alignment`, `Protection` (`elixcee.openpyxl.styles`) | Yes, read and write. Solid fills only; theme colors read as `None`; unset font name/size keep the current values. `Vm.get_style` reads the same data |
| `ws.conditional_formatting.add(range, rule)` | Yes for `CellIsRule`, `FormulaRule`, `ColorScaleRule` (min/50th percentile/max) and `DataBarRule` (min to max) from `elixcee.openpyxl.formatting.rule`. Other kinds: `wb.vm.add_conditional_format` |
| `ws.add_image(Image("logo.png"), "B2")` | Yes (`elixcee.openpyxl.Image`, also `drawing.image.Image`); PNG, JPEG, GIF from a path, bytes or file object. Existing charts and pictures are kept |
| `DataValidation`, `ws.add_data_validation(dv)`, `dv.add(...)` | Yes (`elixcee.openpyxl.worksheet.datavalidation`); written on save |
| `Table`, `TableStyleInfo`, `ws.add_table`, `ws.tables` | Yes (`elixcee.openpyxl.worksheet.table`). Header cells must be filled first; only the style name is applied |
| `BarChart`, `LineChart`, `AreaChart`, `PieChart`, `DoughnutChart`, `ScatterChart`, `RadarChart`, `Reference`, `Series`, `ws.add_chart` (`elixcee.openpyxl.chart`) | Yes, plus `BarChart3D`, `LineChart3D`, `AreaChart3D`, `PieChart3D`, `ProjectedPieChart`, `BubbleChart`, `SurfaceChart`, `StockChart`, combined charts (`bar + line`, second axis), series colors, markers, `DataPoint` fills, trendlines, `DataLabelList`, axis limits/number format/gridlines. Charts in a loaded file are kept but not readable as objects; chart sheets cannot be created |
| File-like objects for `load_workbook`/`save` (`io.BytesIO`) | Yes, binary mode |

The underlying `Vm` is always available as `wb.vm` for everything else in
[elixcee.pyi](../elixcee.pyi).
