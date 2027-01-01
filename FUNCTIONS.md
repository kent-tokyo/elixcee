# elixcee — Function & VBA Coverage Reference

Coverage reference for **elixcee 1.11.0**. See [CHANGELOG](CHANGELOG.md) for versioned changes.
“Done”/“Active” describes the documented subset, not complete Excel equivalence or release status.
Each worksheet function shows the minimum Excel version in which it was introduced as a built-in.

The mode-rich subset has an executable engine contract in
[`compat/formula-contracts.json`](compat/formula-contracts.json). It records accepted
argument shapes, supported and rejected modes, and regression-test anchors. Its
`oracle_status` is deliberately `unverified`: this is an implementation contract,
not a claim of Excel-equivalent results.

---

## Version Legend

| Label | Minimum Excel Version |
|---|---|
| Classic | Excel 2003 and earlier (always built-in) |
| 2007 | Excel 2007+ |
| 2010 | Excel 2010+ |
| 2013 | Excel 2013+ |
| 2019 | Excel 2019+ |
| 365/2021 | Microsoft 365 / Excel 2021+ |
| 2024/365 | Excel 2024 / Microsoft 365 (latest channel) |

---

## VBA at a glance

This section answers "will my macro run?" before the detailed tables below.
The "do not run yet" table was checked again on 2027-01-02 with the 1.11.0 CLI.
"Runs" means the macro finished
without an error; it is not an Excel-oracle comparison. To check your own
code, run `elixcee check Module1.bas --json`: parse errors and unsupported
members (for example `ChartObjects`) are reported with line numbers before
anything is executed.

### Runs today

| Area | Examples |
|---|---|
| Language | `Sub`/`Function`, `Dim`/`Const`/`Static`, `Type`, `Enum`, `Optional`/`ParamArray`/`ByVal`/`ByRef` (in either order with `Optional`), `a Is b` / `Is Nothing`, `If`/`Select Case`/`For`/`For Each`/`Do`/`While`/`GoTo`, `On Error`, `ReDim Preserve`, class modules |
| Data structures | Arrays (including 2-D arrays to and from ranges), `Collection`, `New Scripting.Dictionary` with `For Each k In d.Keys`, `v = d.Items` / `v = d.Keys` then `v(0)` |
| Built-ins | `Split`, `Join`, `Format`, `IIf`, `Choose`, `Switch`, `Left`/`Mid`/`Trim`/`Replace`/`InStr`/`StrReverse`, `CLng`/`CDbl`/`Val`, `Round`/`Int`/`Fix`, `Date`/`Now`/`Timer`/`DateAdd`/`DateDiff`, `UBound`/`LBound`, `IsNumeric`/`IsEmpty`/`IsError` |
| Cell values | `Range("A1").Value`, `Cells(r, c).Value`, `Range("A1:B2").Value = arr`, `v = Range("A1:A9").Value`, `.Value2`, `.Formula`, `.FormulaR1C1` |
| Addresses | `Range("A" & n)`, `Range(addr)`, `Range(Cells(1, 1), Cells(n, 3))`, `Range("A1", "C3")`, `ws.Range("A" & n)` |
| Navigation | `.Offset`, `.Resize`, `.End(xlUp)`, `.CurrentRegion`, `.EntireRow`, `.EntireColumn`, `.Cells(r, c)`, `.Rows`/`.Columns` chained on any Range, Range variable or `ws.Cells(...)`: `Set r = Range("A1").Offset(1, 0)`, `ws.Cells(ws.Rows.Count, "A").End(xlUp).Row`, `r.End(xlDown).Offset(1).Value = x`; `ActiveCell`, `Selection`, `Intersect(...)` as a Range |
| Find | `Set r = Range("A:A").Find("x", LookAt:=xlWhole)`, `Cells.Find(...)`, `Columns(1).Find(...)`, `r.FindNext(r)`, `If r Is Nothing`, `Range("A:A").Find("x").Row` |
| Range variables | `Set r = Range("B2")`, then `r.Address`, `r.Row`, `r.Column`, `r.Rows.Count`, `r.Count`, `r.Text`, `r.HasFormula`, `r.NumberFormat`, `r.Areas.Count`; `Set r = ActiveSheet.UsedRange`; `For Each c In r.Offset(1).Resize(3)`; `If Not r Is Nothing` |
| Sheet variables | `Set ws = Worksheets("Sheet1")` or `Worksheets(i)` (tab order), then `ws.Range(...)`, `ws.Cells(...)`, `ws.UsedRange`; `With Worksheets(i)`; `For Each ws In Worksheets` |
| Sheet code names | `Sheet1.Range("A1").Value`, `shData.Cells(r, c)`, `With shData`, `Set ws = shData`, `ws.CodeName`. Names come from the workbook's code names (`<sheetPr codeName>`, kept when a tab is renamed); a workbook without code names maps `SheetN` to a tab named `SheetN`. `Worksheets.Add` assigns the next free `SheetN` |
| `With` reads | `.Cells(.Rows.Count, 1).End(xlUp).Row`, `x = .Range("A1").Value`, `.Range("A1").Offset(1).Address` inside `With ws` / `With Range(...)` |
| `InputBox` | `InputBox(prompt, [title], [default])` and `Application.InputBox(..., Type:=1/2/4/8)` never open a dialog. For `Type:=8` the answer is a reference (`B2:C5`, `Data!$A$1`), so `Set r = Application.InputBox("Pick", Type:=8)` gets a Range; Cancel raises "Object required" as in Excel. The host answers them in order (CLI `--input <text>`, repeatable; Rust `Vm::input_box_responses` or `Vm::input_box_handler`; Python `set_input_box_responses`). Unanswered, `InputBox` returns its Default or `""`, and `Application.InputBox` its Default or `False` (Cancel). `elixcee check` lists each call |
| `Dir` | Off by default (a `SECURITY: blocked external VBA effect` error). With CLI `--allow-dir <dir>` (Rust `Vm::allow_dir`, Python `allow_dir`) `Dir("*.csv")`, `Dir("sub\*.xlsx")`, `Dir(path, vbDirectory)` and the `f = Dir` continuation list names inside that directory only; paths that leave it are refused. Not available in WebAssembly |
| Formatting | Read and written on any Range, Range variable, `Selection`, `.Cells(...)` inside `With`, and saved with the workbook: `NumberFormat`, `Font.Bold`/`.Italic`/`.Underline`/`.Strikethrough`/`.Size`/`.Name`/`.Color`, `Interior.Color`, `HorizontalAlignment`, `VerticalAlignment`, `WrapText`, `ColumnWidth`, `RowHeight`, `EntireRow.Hidden`/`EntireColumn.Hidden`, `Interior.ColorIndex`/`Font.ColorIndex` (Excel's 56-colour palette; `xlNone` clears the fill), `IndentLevel`, `NumberFormatLocal` (same as `NumberFormat`). `With Range("A1").Font` / `With r.Interior` blocks work. Reads include the loaded file's own styles; a mixed range reads `Null`. Colors use `RGB(...)` and `vbRed`-style constants; theme colors in a loaded file read as black (font) or white (fill) |
| Merged cells | `Range("A1:C1").Merge`, `.Merge Across:=True` (each row on its own), `.UnMerge`, `.MergeCells = True/False`, reading `.MergeCells` (`True`, `False`, or `Null` for a partly merged range) and `.MergeArea` (`Range("B1").MergeArea.Address`, `r.MergeArea.UnMerge`), on any Range, Range variable, `Selection` or inside `With`. As in Excel, merging keeps only the upper-left value, a merge the range touches is absorbed into the new one, a single cell is left alone, and `UnMerge` removes every merge the range touches. Saved with the workbook. Excel's "keep only the upper-left value" prompt is never shown |
| `Selection` / `ActiveCell` | `Range("B2:C3").Select` then `Selection.Font.Bold = True`, `ActiveCell.Value = 1`, `ActiveCell.Offset(1, 0).Select`, `For Each c In Selection`. Each sheet keeps its own selection; it starts at A1 |
| Scheduling | `Application.OnTime Now + TimeValue("00:00:05"), "Helper"` runs `Helper` after the macro finishes, earliest time first, without waiting; `Schedule:=False` cancels. A procedure that keeps rescheduling itself stops with an error after 100 runs |
| Editing | `ClearContents`/`Clear`/`ClearFormats` (also `Cells.ClearContents`, `ws.Range(...).ClearContents`), `Delete`/`Insert` with or without `Shift:=` (shifts whole rows or columns, not a partial block), `Rows(2).Delete`, `Columns("B").Insert`, `EntireRow.Delete`, `Copy Destination:=...` or positional `Copy Range("C1")`, `PasteSpecial xlPasteValues`, `Sort` (`Key1`–`Key3`, `Order1`–`Order3`, `Header:=xlYes/xlNo/xlGuess`, `MatchCase`, `Orientation:=xlLeftToRight`, `DataOption`; also on Range variables and a single cell's current region), `ws.Sort` / `lo.Sort` with `.SortFields.Clear`, `.SortFields.Add`/`Add2` (`Order`, `CustomOrder`, `DataOption`), `.SetRange`, `.Header`, `.MatchCase`, `.Orientation`, `.Apply` (formulas move with their rows, relative references adjusted; cell formatting stays in place; sorting by color or icon is refused), `Replace`, `AutoFilter` (see Filtering), `RemoveDuplicates`, `SpecialCells`, `Union` |
| Filtering | `Range("A1").AutoFilter Field:=2, Criteria1:=">=100"` on any Range, Range variable, `ws.Range(...)`, `.CurrentRegion` or inside `With` (one cell or a header row grows to the list under it). Criteria: values (`"East"`, case ignored), comparisons (`">5"`, `"<>x"`), wildcards (`"a*"`, `"=*an*"`), blanks (`"="`) and non-blanks (`"<>"`), two conditions with `Operator:=xlAnd`/`xlOr` and `Criteria2:=`, `Criteria1:=Array("East", "North"), Operator:=xlFilterValues`, dates with `Criteria2:=Array(1, "3/1/2024")` (0 year, 1 month, 2 day), `xlTop10Items`/`xlBottom10Items`/`xlTop10Percent`/`xlBottom10Percent`. Several fields combine; `Field:=n` alone clears one; a bare `.AutoFilter` turns the filter off. On a table, `lo.Range.AutoFilter ...` filters the table. `ws.ShowAllData` (Error 1004 when nothing is filtered, as in Excel), `ws.AutoFilterMode` (read; `= False` removes), `ws.FilterMode`, `ws.AutoFilter.Range`, `ws.AutoFilter.ShowAllData`, `lo.AutoFilter.ShowAllData`/`.FilterMode`. `r.AdvancedFilter xlFilterInPlace, Range("E1:F3")` and `Action:=xlFilterCopy, CopyToRange:=Range("H1"), Unique:=True` (criteria rows OR, columns AND, plain text means "begins with"; labels in the copy-to row pick the columns). `SpecialCells(xlCellTypeVisible).Copy` pastes the visible rows as one block. Criteria are saved as Excel's own `autoFilter`. Cell-color, icon and dynamic (`xlFilterDynamic`) filters and computed (formula) advanced criteria are skipped and reported |
| Workbook objects | `Range(...).Name = ...`, `ActiveSheet.ListObjects.Count` / `ws.ListObjects.Count` (tables in the loaded file), `Workbooks.Count`, `ThisWorkbook.Name`/`.Path`/`.FullName` (the `--file` workbook; `Path` is `""` when no file was loaded), `Application.PathSeparator` |
| Other workbooks | Only workbooks the host passes in (CLI `--workbook data.xlsx`, repeatable; Python `vm.add_workbook(path)`; Rust `Vm::add_host_workbook_file`). `Workbooks.Open("C:\in\data.xlsx")` / `Workbooks.Open Filename:=...` finds one by file name (the folder is ignored and never read) and activates it, so unqualified `Range`/`Worksheets(...)`/`ActiveSheet` then refer to it, as in Excel. `Set wb = Workbooks.Open(...)`, `Workbooks("data.xlsx")` / `Workbooks("data")` / `Workbooks(2)`, `wb.Worksheets(...)`, `For Each ws In wb.Worksheets`, `With wb.Worksheets("Data")`, `wb.Name`, `wb.Activate`, `ThisWorkbook.Activate`, `wb.Close [SaveChanges:=False]`, `Workbooks.Count`, and `Copy` between workbooks. Only cell values are read (formula cells give their cached value). Changes to another workbook stay in memory (Python `vm.workbook_cells(name, sheet)`); `wb.Save`, `Close SaveChanges:=True`, and adding, deleting or renaming its sheets are refused. The run ends with ThisWorkbook active |
| Tables (`ListObject`) | `ws.ListObjects.Add(xlSrcRange, ws.Range("A1:C10"), , xlYes).Name = "Sales"` (headers required, style `TableStyleMedium2`), `Set lo = ws.ListObjects("Sales")` / `ws.ListObjects(1)`, `lo.Name` (read and rename), `lo.Range`, `lo.DataBodyRange`, `lo.HeaderRowRange`, `lo.ListRows.Count`, `Set lr = lo.ListRows.Add` (appends below the table; the row under it must be empty), `lr.Range(1, 2).Value = ...`, `lo.ListRows(i).Delete`, `lo.ListRows(i).Range.Value = Array(...)`, `For Each lr In lo.ListRows`, `lo.ListColumns("Qty").Index`, `lo.ListColumns(1).Name`, `lo.ListColumns("Qty").DataBodyRange`, `lo.Resize`, `TypeName(lo)`. Tables in a loaded file work the same way and are saved with the workbook. Inserting a row in the middle (`ListRows.Add(2)`), totals rows and table slicers are not modeled |
| Data validation | `Range("B2:B20").Validation.Add Type:=xlValidateList, Formula1:="Yes,No"` (also `xlValidateWholeNumber`/`Decimal`/`Date`/`Time`/`TextLength`/`Custom` with `Operator:=`, `Formula2:=`, `AlertStyle:=`), `.Delete`, `.Modify`, `.IgnoreBlank`, `.InputTitle`/`.InputMessage`, `.ErrorTitle`/`.ErrorMessage`, `.ShowInput`/`.ShowError`, `.AlertStyle`, and reading `.Type`/`.Formula1`/`.Operator` back, also inside `With r.Validation`. Saved with the workbook. `Add` on cells that already have validation fails as in Excel (call `.Delete` first). Validation is not enforced while the macro runs |
| Conditional formatting | `r.FormatConditions.Add(Type:=xlCellValue, Operator:=xlGreater, Formula1:="=100")`, `Type:=xlExpression, Formula1:="=$A1<0"`, `Type:=xlTextString, String:="x", TextOperator:=xlContains`, `AddUniqueValues` (`.DupeUnique`), `AddTop10` (`.TopBottom`, `.Rank`, `.Percent`), `AddAboveAverage` (`.AboveBelow`), `AddDatabar`, `AddColorScale ColorScaleType:=2/3`; then `.Interior.Color`, `.Font.Color`/`.Bold`/`.Italic`/`.Underline`, `.StopIfTrue` on the result, a `Set fc = ...` variable or `With ... End With`; `r.FormatConditions.Count`, `r.FormatConditions(i)`, `.Delete`, `Cells.FormatConditions.Delete`. Saved with the workbook. Rules from a loaded file can be counted and cleared for the whole sheet, not edited one by one |
| `Range.Value = array` | `Range("A1:C3").Value = arr` lays a 2-D array over the range and repeats a 1-D array (`Array(...)`) on every row; cells past the array's edge get `#N/A`, as in Excel |
| `TypeName` of objects | `TypeName(ws)` is `Worksheet`, `TypeName(r)` and `TypeName(r.Offset(1))` are `Range`, also `ActiveSheet`, `ThisWorkbook`, `Collection`, `Dictionary`, and a class instance's class name as written. `TypeName(Range("A1"))` still reports its value's type, the same as `TypeName(Range("A1").Value)` |
| Sheets | `Worksheets.Add [Before:=/After:=...]` (activates the new sheet), `Worksheets.Add.Name = "X"`, `.Delete` (also `ws.Delete` on a sheet variable or code name), `ws.Copy After:=Worksheets(Worksheets.Count)` (the copy is named `Name (2)` and becomes the active sheet), `ws.Move Before:=Worksheets(1)`, `ws.Tab.Color = RGB(...)` / `.Tab.ColorIndex` (`xlNone` clears it), `ws.Calculate`, `ws.Columns("A:E")` / `ws.Rows(1)` on a sheet variable, `.Protect`, `.Name`, `.Visible`, `.Activate` |
| Borders | `Range("A1:F20").Borders.LineStyle = xlContinuous`, `.Borders(xlEdgeBottom).Weight = xlMedium` (also `xlEdgeLeft`/`Top`/`Right`, `xlInsideVertical`/`Horizontal`), `.LineStyle` (`xlContinuous`, `xlDash`, `xlDot`, `xlDouble`, `xlLineStyleNone`, ...), `.Weight`, `.Color`, `.ColorIndex`, `r.BorderAround xlContinuous, xlThick`; on Range variables and inside `With`. Saved with the workbook |
| Page setup and printing | `With ws.PageSetup`: `.Orientation`, `.PaperSize` (`xlPaperA4`, `xlPaperA3`, `xlPaperB4`, `xlPaperLetter`, ...), `.Zoom` / `.Zoom = False` with `.FitToPagesWide` / `.FitToPagesTall`, `.LeftMargin`/`.RightMargin`/`.TopMargin`/`.BottomMargin`/`.HeaderMargin`/`.FooterMargin` (points; `Application.InchesToPoints` / `CentimetersToPoints`), `.CenterHorizontally`/`.CenterVertically`, `.PrintGridlines`, `.PrintHeadings`, `.BlackAndWhite`, `.Draft`, `.Order`, `.FirstPageNumber`, `.LeftHeader`/`.CenterHeader`/`.RightHeader` and the three footers (`&P`, `&N`, `&D` codes kept as written), `.PrintArea = "A1:F50"`, `.PrintTitleRows = "$1:$2"`, `.PrintTitleColumns`. Read back what the macro set (Excel's defaults otherwise), and saved: the sheet's page setup, margins, print options and headers merge over the loaded file's, and the print area and titles become `Print_Area` / `Print_Titles` names. A loaded file's headers, footers and page breaks are kept on save |
| Names | `ThisWorkbook.Names.Add Name:="Sales", RefersTo:="=Data!$A$1:$A$9"` (also `ActiveWorkbook.Names.Add`, and `ws.Names.Add` for a sheet-level name) is saved with the workbook, and `Range("Sales")` resolves it in the macro |
| Tidying a report | `Columns("A:G").AutoFit` (a column gets the width of its widest displayed text, East Asian characters counting double), `Rows("1:5").AutoFit` (drops fixed heights), `r.Replace What:=, Replacement:=, LookAt:=xlWhole/xlPart, MatchCase:=` (`*`/`?` wildcards; also inside formulas), `r.RemoveDuplicates Columns:=Array(1, 3), Header:=xlYes` (text compared case-insensitively; kept rows move up, values only), `r.AddComment "text"`, `r.ClearComments`, `ws.Hyperlinks.Add Anchor:=r, Address:="https://...", SubAddress:="'Sheet'!A1", TextToDisplay:="..."`, `SpecialCells(xlCellTypeBlanks).Value = 0` (a value written to every area) |
| `WorksheetFunction` / `Application` | Every function in the formula engine (see the tables below), for example `WorksheetFunction.VLookup`, `SumIfs`, `CountIfs`, `Max`; `Application.Match`/`VLookup` return an error value instead of raising (`If IsError(v)`); `Application.Evaluate("1+2")`, `Application.Run "Helper"`, `Application.Wait` (no wait) |
| UI statements | `MsgBox` (text is returned in the run's `messages`), `ScreenUpdating`, `DisplayAlerts`, `StatusBar`, `DoEvents` are accepted and have no UI effect. `MsgBox(...)` used as a function returns the dialog's default button (`vbOK`, or `vbYes` for `vbYesNo`; `vbDefaultButton2` picks the second) |
| `Range.Value` as an array | `v = ws.Range("A1:G100").Value` (or `.CurrentRegion.Value`) is a 2-D array indexed `v(1 To rows, 1 To columns)`, even for one row or column, as in Excel |
| Recalculation | `Application.Calculate` / `CalculateFull` recalculate the workbook |

### Common idioms that do not run yet

| Idiom | Result today | Write instead |
|---|---|---|
| `r.Comment.Text`, `ThisWorkbook.Names("X").Delete` | Error | Use `AddComment` / `ClearComments`, `Names.Add` |
| `ws.Hyperlinks.Delete` | Skipped and reported | `Hyperlinks.Add` works |
| `Evaluate("1+2")` without `Application.` | Error (unknown function) | `Application.Evaluate("1+2")` or `[1+2]` |
| `CDec(x)` | Error (unknown function) | `CCur(x)` for up to four decimal places, or `CDbl(x)` |
| `Erase a, b` | Parse error | One `Erase` per array |
| `Application.Version`, `Application.OperatingSystem` | Error | Pass the value in from the host |
| `CreateObject("VBScript.RegExp")` | Blocked | `Like`, or `REGEXTEST` / `REGEXEXTRACT` / `REGEXREPLACE` in a formula |
| `ws.Copy` / `ws.Move` without `Before:=`/`After:=` (a new workbook), `PrintOut`, `PrintPreview` | Skipped and reported: nothing is printed or opened when running headless | Save the workbook and print it elsewhere |
| `ActiveSheet.PivotTables`, `ChartObjects`, `Shapes` | Error, or skipped and reported (`elixcee check`, the run's `skipped` list) | Not modeled |

A skipped statement is never silent: each run lists them (CLI `warning:`
lines on stderr, `"skipped"` in `--json`, Python `vm.skipped`), and
`--fail-on-unsupported` (Python `vm.fail_on_unsupported = True`) stops the run
on the first one instead (error E1013).

### Blocked on purpose

The VM never touches files, processes, the network or COM. These stop the
run with a `SECURITY: blocked external VBA effect` error instead of being
emulated: `CreateObject(...)` (including `Scripting.FileSystemObject`;
`CreateObject("Scripting.Dictionary")` is the one exception and gives the
in-memory dictionary), `Shell`, `Open ... For Output`,
`Workbooks.Open` of a file the host did not pass in (see "Other workbooks"
above), `ThisWorkbook.Save`/`SaveAs`, and `Dir` unless the host
allows a directory (`--allow-dir`, read-only listing of names). Load and save workbooks from
the host instead (`elixcee.load_workbook`/`save_workbook`, or the CLI's
`--file`/`--output`).

---

## VBA Syntax

| Syntax | Example | Status |
|---|---|---|
| Sub / End Sub | `Sub MySub() ... End Sub` | Done |
| Variable assignment | `a = 10` | Done |
| Cell write | `Cells(1, 1).Value = a` | Done |
| Cell read | `x = Cells(1, 1).Value` | Done |
| Comment | `' comment` | Done |
| Application.Calculation | `Application.Calculation = xlCalculationAutomatic` | Done |
| Arithmetic expressions | `Cells(1, 1).Value = a + 1` | Done |
| For loop | `For i = 1 To N ... Next i` | Done |
| For loop (step) | `For i = 10 To 1 Step -2` | Done |
| If / Else | `If x > 0 Then ... Else ... End If` | Done |
| Single-line If | `If x > 0 Then y = 1 Else y = 2` | Done |
| Do While loop | `Do While x > 0 ... Loop` | Done |
| Select Case | `Select Case x ... End Select` | Done |
| While / Wend | `While x > 0 ... Wend` | Done |
| For Each | `For Each cell In Range("A1:A5")`, `For Each item In collection` | Done (Range / built-in Collection / Dictionary.Keys) |
| With block (sheet) | `With Sheets("Sheet1") ... End With` | Done |
| With block (UDT) | `With p ... .Field = val ... End With` | Done |
| On Error Resume Next | `On Error Resume Next` | Done |
| On Error GoTo label | `On Error GoTo ErrH` | Done |
| Err.Number / Err.Description | Read the number/description of the most recent caught error | Done |
| Err.Clear | Reset `Err.Number` to 0 and `Err.Description` to `""` | Done |
| Err.Raise | `Err.Raise Number[, Source][, Description]` — `Source` is parsed (so `Description` in the 3rd slot is never misread) but not modeled as a readable property | Done |
| Function / Call | `Function Foo() ... End Function` | Done |
| Exit For / Exit Sub | `Exit For`, `Exit Sub` | Done |
| Array / ReDim | `Dim arr(10)`, `Dim arr(2 To 8)`, `Dim arr()` (dynamic, sized later via `ReDim`), `ReDim arr(n)` | Done |
| Erase | `Erase arr` — resets a fixed-size array's elements to `Empty` in place; comma-separated `Erase a, b` isn't parsed | Done |
| Option Base | `Option Base 1` — sets the default array lower bound (for declarators without an explicit `lo To hi`) | Done |
| Multi-declarator Dim | `Dim a As Integer, b As Range` | Done |
| Const | `Const PI = 3.14` | Done |
| Type ... End Type | User-defined types (UDT) | Done |
| Nested UDT | Field of type UDT (`p.Addr.Street`) | Done |
| Array of UDT | `Dim arr(10) As MyType` | Done |
| Named ranges | `Range("A1:B3").Name = "MyData"` | Done |
| Debug.Print | `Debug.Print x` | Done (no-op) |
| Option Explicit | `Option Explicit` | Done (ignored) |
| Like operator | `s Like "a[!0-9]*"` — `?`, `*`, `#`, `[...]`, `[!...]` | Done |
| Date literals | `#2020-01-02#`, `#3/15/2021 10:30#` (US month/day order) | Done |
| Date built-ins | `DateSerial`, `TimeSerial`, `DateAdd`, `DateDiff`, `Year`/`Month`/`Day`, `Hour`/`Minute`/`Second`, `Weekday`, `CDate`, `IsDate` | Done |
| String built-ins | `InStrRev`, `StrComp`, `StrConv` (case, `vbWide`, `vbNarrow`, `vbKatakana`, `vbHiragana`), `LenB`, `Space`, `String`, `Replace` with start/count/compare, `InStr` with compare | Done |
| Number built-ins | `Hex`, `Oct`, `Exp`, `Log`, `CVErr` | Done |

### Collection Object

| Property / Method | Behavior |
|---|---|
| `Dim c As New Collection` / `Set c = New Collection` | **Active** — creates an empty built-in Collection |
| `c.Add item [, key] [, before] [, after]` | **Active** — Variant values, case-insensitive string keys, and 1-based positioning; named arguments are accepted |
| `c.Add objectVariable` | **Active** — preserves Range/Worksheet/Workbook/Collection/class-instance identity |
| `Call c.Add(...)` / `Call c.Remove(...)` | **Active** — parenthesized `Call` spelling preserves the same key/order semantics |
| `c.Count` | **Active** |
| `c.Item(index_or_key)` / `c(index_or_key)` | **Active** — numeric indices are 1-based |
| `Set x = c.Item(index_or_key)` / `Set x = c(index_or_key)` | **Active** — retrieves an object-valued item without losing identity |
| `c.Remove index_or_key` | **Active** |
| `For Each item In c` | **Active** — iterates over a stable value/object snapshot in insertion order |
| `Set alias = c` | **Active** — aliases share Add/Remove mutations |
| `With c ... .Add/.Remove/.Count/.Item ... End With` | **Active** — object-valued `Item` may also be a direct With target |

Object-valued items must originate from a live Set-assigned object variable or
another Collection item, and must be retrieved with `Set`; plain scalar
assignment reports an explicit error. Collection size uses the same
configurable element budget as VBA arrays. Unreachable nested/self-referential
Collection graphs are reclaimed by VM reachability.

### In-memory Dictionary

`Scripting.Dictionary` is an in-memory object inside the VM (since 1.0.9), not a
COM object.

| Operation | Supported subset |
|---|---|
| `Dim d As New Scripting.Dictionary` / `Set d = New Scripting.Dictionary` / `Set d = CreateObject("Scripting.Dictionary")` | New VM-local dictionary |
| `d.Add key, item` / `d.Exists(key)` | Insert unique keys / query membership |
| `d.Item(key)` / `d(key)` | Read an item; a missing key is added with an Empty value, as in VBA, so `d(k) = d(k) + x` totals work; object values require `Set` |
| `d(key) = v` / `d.Item(key) = v` | Update or add |
| `d.Remove key` / `d.RemoveAll` / `d.Count` | Delete / clear / size |
| `d.CompareMode = 0` or `1` | Case-sensitive default or lowercase-normalized text comparison; cannot change mode while entries remain |
| `For Each key In d.Keys` | Snapshot of normalized string keys in insertion order |

Keys are coerced with VBA string conversion: numeric and string keys with the same
text collide, `""` and `Empty` are ordinary keys (`Null` is rejected), and text mode
stores lowercased keys.
This is **not full Scripting.Dictionary key-type/locale compatibility**. Item assignment,
full Keys/Items array semantics, and unlisted members are not promised.
Other `CreateObject` ProgIDs, COM, filesystem, and network access remain blocked.

### Class Modules

| Construct | Behavior |
|---|---|
| Exported `.cls` / `VERSION 1.0 CLASS` | **Active** — registered outside the standard-module procedure namespace |
| `Dim x As New ClassName` / `Set x = New ClassName` | **Active** — creates a VM-local object identity and runs zero-argument `Class_Initialize` when present |
| Module-level instance fields | **Active** — scalar and object-valued state; names are case-insensitive and `Private` access is enforced |
| `Call x.Method(...)` / `x.Method args` | **Active** — invokes a class `Sub`; zero-argument calls use the explicit `Call x.Method` spelling |
| `value = x.Function(...)` / `Set value = x.Function(...)` | **Active** — invokes scalar- or object-returning class `Function`; typed scalar/object arguments are supported |
| `Property Get` / `Property Let` / `Property Set` | **Active** — scalar/object and indexed properties; object assignment and retrieval require `Set` |
| Object-valued parameters | **Active** — typed class/object parameters preserve reference identity in class Subs and Functions |
| `Class_Terminate` | **Active** — runs once when an unreachable instance is reclaimed; termination failures propagate |
| `Event` / `RaiseEvent` / `WithEvents` | **Active** — `RaiseEvent` calls `variable_Event` in every object whose `WithEvents` variable holds the source, oldest object first; `ByRef` arguments carry back to the source. Class modules only |
| `CallByName(obj, name, VbGet/VbLet/VbMethod[, args])` | **Active** — class instances and host-application objects |
| `TypeOf x Is T` | **Active** |
| `Implements InterfaceName` | **Active** — validates Sub/Function/Property signatures; an interface-typed variable dispatches only its contract to VBA-style `Interface_Member` implementations, while a concrete-typed variable uses direct members |
| `Public` / `Private` / `Friend` | **Active** — private class members are class-only; Friend remains project-visible |
| `Dim objects(...) As ClassName` | **Active** — fixed/dynamic, multidimensional object arrays with `Set`, `ReDim [Preserve]`, and `Erase` |
| `With x` / `With collection.Item(...)` | **Active** — field and method access keeps the same instance identity |
| Collection storage / `For Each` | **Active** — class instances are object-valued Collection entries |

Property index arguments and class Function arguments preserve declared
scalar/object types. Interface static types are retained across assignment,
typed parameters, class fields, and `With`. Function calls require parentheses;
a zero-argument Sub uses explicit `Call x.Method`.

### Range Object

| Property / Method | Behavior |
|---|---|
| `Range("A1")` / `Cells(1, 1)` without `.Value` | **Active** — default `Value` read/write; a multi-cell read returns a Variant array |
| `Range("A" & n)` / `Range(addr)` / `Range(Cells(1, 1), Cells(n, 3))` / `Range("A1", "C3")` | **Active** — the address is evaluated when the statement runs, wherever a literal address is accepted |
| `Set r = rng.Find(What, [After], [LookIn], [LookAt], [SearchOrder], [SearchDirection], [MatchCase])` | **Active** — positional or `Name:=` arguments; `*`, `?` and `~` wildcards; `Nothing` when nothing matches. The receiver can be `Range(...)`, a Range variable, `Cells`, `Columns(n)`, `Rows(n)`, `ws.Range(...)` or `ws.Cells` |
| `Set r = rng.FindNext(r)` / `rng.FindPrevious(r)` | **Active** — repeats the last `Find`, wrapping around |
| `Set r = Range("B2:D4")` then `r.Cells(row, col)` | **Active** — 1-based coordinates relative to the first area's top-left cell |
| `r.Range("A1:B2")` | **Active** — A1 address relative to the first area's top-left cell |
| `r(row, col)` / `r.Item(row, col)` | **Active** — default Range `Item`, returning a Range object in `Set` context or its default value in scalar context |
| `r(index)` / `r.Item(index)` | **Active** — 1-based row-major item within the first area; out-of-range access is rejected |
| `With r ... .Cells/.Range/.Value ... End With` | **Active** — all relative members share the same captured Range target |

Relative addressing currently anchors to the first area of a multi-area Range.
`SpecialCells(Type[, Value])` supports every `XlCellType` constant:
`xlCellTypeAllFormatConditions`, `xlCellTypeSameFormatConditions`,
`xlCellTypeAllValidation`, `xlCellTypeSameValidation`, `xlCellTypeComments`,
`xlCellTypeFormulas`, `xlCellTypeConstants`, `xlCellTypeBlanks`,
`xlCellTypeLastCell`, and `xlCellTypeVisible`. Constants and formulas accept
the additive `xlNumbers` / `xlTextValues` / `xlLogical` / `xlErrors` mask.
Legacy comments/notes are recognized; threaded comments are outside this model.
`SameValidation` and `SameFormatConditions` use the receiver's first cell as
their deterministic anchor. Conditional-format sameness means membership in
the same worksheet `<conditionalFormatting>` rule block(s), because rule
evaluation itself remains opaque.

### Worksheet / Workbook Objects

| Property / Method | Behavior |
|---|---|
| `Worksheets(key)` / `Sheets(key)` | **Active** — any expression: a name, or a 1-based index in tab order (`Worksheets(i)`); usable directly, with `Set ws = ...` or `With Worksheets(i)` |
| `For Each ws In Worksheets` / `Sheets` / `ThisWorkbook.Worksheets` | **Active** — each sheet in tab order |
| `ws.Name` | **Active** — readable/writable; live Worksheet and Range references survive the rename |
| `ws.Index` | **Active** — read-only, 1-based workbook tab position |
| `ws.Visible` | **Active** — readable/writable with `xlSheetVisible`, `xlSheetHidden`, or `xlSheetVeryHidden`; hiding the active or last visible sheet is rejected |
| `ws.UsedRange` | **Active** — returns the occupied rectangle, or `A1` for an empty sheet |
| `ws.Activate` / `ws.Select` | **Active** — changes `ActiveSheet`; hidden sheets are rejected |
| `ThisWorkbook.Name` / `ActiveWorkbook.Name` / `wb.Name` | **Active** — current loaded workbook name |
| `ThisWorkbook.ActiveSheet` / `wb.ActiveSheet` | **Active** — returns the current Worksheet reference |
| `Worksheets.Count` / `Sheets.Count` / `wb.Worksheets.Count` | **Active** — current worksheet count |

This is an in-memory object-model subset. Save/SaveAs/Close, external links,
windows, chart creation/general editing, Pivot cache recalculation, and other
desktop or external-effect members are not part of the supported contract.
Loaded-workbook OOXML editing additionally exposes bounded Python methods for
selected existing Chart-series formulas, Chart title text, two-cell Drawing
anchor markers, and worksheet-backed Pivot source fields; these are not VBA
object-model members.

### Application Object

| Property / Method | Behavior |
|---|---|
| `Application.Calculation = xlCalculationManual` | **Active** — disables auto-recalculation |
| `Application.Calculation = xlCalculationAutomatic` | **Active** — re-evaluates all formula cells |
| `Application.ScreenUpdating = False/True` | **No-op** (no screen) |
| `Application.EnableEvents = False/True` | **Active** — controls explicit `Vm.run_event` / Python `Vm.run_event` and `run_worksheet_change` dispatch; ordinary cell writes do not auto-fire events |
| `Application.DisplayAlerts = False/True` | **No-op** (no dialogs) |
| `Application.StatusBar = "..."` / `False` | **No-op** (no UI) |
| `Application.Cursor = xlWait` / `xlDefault` | **No-op** (no UI) |
| `Application.CutCopyMode = False` | **No-op** (no clipboard) |

---

## Worksheet Functions

Function names below describe implemented subsets, not independently verified
Excel equivalence. Workbook recalculation (`Vm::recalculate_all`,
`formula::calculate_workbook`) resolves sheet-qualified references such as
`Sheet2!A1:B3`; the single-sheet `formula::evaluate` entry point rejects them.
Per-function mode coverage and independent oracle tests are tracked in
[G3–G4](ROADMAP.md).

### Formula syntax

| Syntax | Example | Notes |
|---|---|---|
| Arithmetic, comparison, concatenation | `=A1*2+B1/4`, `=A1<>B1`, `="a"&B1` | |
| Exponent | `=2^3^2` (64), `=-2^2` (4) | Left-associative; unary minus binds tighter, as in Excel. `0^0` is `#NUM!`, `0^-1` is `#DIV/0!` |
| Percent | `=10%`, `=A1*5%` | Postfix, divides by 100 |
| Repeated signs | `=--(A1:A5>2)` | |
| Scientific notation | `=1E3`, `=2.5e-4`, `=.5` | |
| Error literals | `=IFERROR(#N/A,0)`, `=#DIV/0!` | `#NULL!` `#DIV/0!` `#VALUE!` `#REF!` `#NAME?` `#NUM!` `#N/A` |
| Array constants | `={1,2;3,4}`, `=VLOOKUP(2,{1,"a";2,"b"},2,FALSE)` | `,` separates columns, `;` rows; constants only |
| Ranges as arrays | `=SUMPRODUCT((A1:A5>2)*A1:A5)`, `=MAX(IF(A1:A5<4,A1:A5))`, `=SUM(A1:A3^2)` | Element-wise with Excel's 1-row/1-column broadcasting |
| File prefixes | `=_xlfn.XLOOKUP(...)`, `=_xlfn._xlws.FILTER(...)`, `_xlpm.x` | How Excel stores newer functions and LAMBDA parameters in XLSX |
| Whole columns / rows | `=SUM(A:A)`, `=VLOOKUP(x,Sheet2!$A:$C,3,0)`, `=SUM(2:5)` | Evaluated over the used part of the sheet; `ROWS`/`COLUMNS`/`INDEX`/`OFFSET` see the full grid. Row/column inserts keep the `A:A` form |
| Sheet-qualified references | `=Sheet2!A1`, `='Sales 2026'!B2:B9` | Workbook recalculation only |
| 3D references | `=SUM(Jan:Mar!B2)`, `=AVERAGE('Q1 Jan:Q1 Mar'!B2:B9)` | Arguments of aggregate functions; sheets in tab order (VM, WASM, `calculate_workbook_with_sheet_order`); moving, inserting or deleting a sheet changes the span as in Excel. `#REF!` elsewhere, for a missing end sheet, or for a multi-sheet span when the caller gives no tab order (`calculate_workbook` on a plain map). Renames update either end |
| Spill references | `=SUM(A1#)`, `=ROWS(Sheet2!B2#)` | The array returned by the anchor cell's formula (`ANCHORARRAY`); `#REF!` when the anchor holds no formula |
| Implicit intersection | `=@A1:A9`, `=@{5,6}` | `SINGLE`: the first element (the formula's own row/column is not yet used to pick it) |

### Arithmetic & Statistical

| Function | Description | Excel |
|---|---|---|
| `SUM` | Sum of a range | Classic |
| `AVERAGE` | Average of a range | Classic |
| `MIN` / `MAX` | Minimum / Maximum value | Classic |
| `COUNT` / `COUNTA` | Count of numeric / non-empty cells | Classic |
| `PRODUCT` | Product of all values | Classic |
| `MEDIAN` | Median value | Classic |
| `LARGE` / `SMALL` | Kth largest / smallest | Classic |
| `RANK` | Rank of a number | Classic |
| `ROUND` / `ROUNDUP` / `ROUNDDOWN` | Rounding functions | Classic |
| `INT` | Floor (toward negative infinity) | Classic |
| `TRUNC` | Truncate toward zero | Classic |
| `MOD` | Modulo | Classic |
| `RAND` | Random float 0–1 | Classic |
| `RANDBETWEEN` | Random integer in range | Classic |
| `RANK` / `RANK.EQ` / `RANK.AVG` | Rank a number in a list | Classic / 2010 / 2010 |
| `SUMPRODUCT` | Sum of element-wise products | Classic |
| `COMBIN` | Number of combinations C(n, k) | Classic |
| `COUNTIF` / `SUMIF` / `AVERAGEIF` | Conditional count / sum / average | 2007 |
| `COUNTIFS` / `SUMIFS` / `AVERAGEIFS` | Multi-criteria count / sum / average | 2007 |
| `SUBTOTAL` | Aggregate with selectable function (1–11 leave out rows a filter hides, 101–111 every hidden row; nested aggregates are ignored) | Classic |
| `AGGREGATE` | Extended subtotal (1–21; options 0–7 filter nested aggregates, errors and, with 1/3/5/7, hidden rows) | 2010 |
| `PERCENTILE` / `PERCENTILE.INC` | Percentile (inclusive) | Classic / 2010 |
| `PERCENTILE.EXC` | Percentile (exclusive) | 2010 |
| `PERCENTOF` | Percentage represented by a subset of a data set | 365 |
| `PERCENTRANK` / `PERCENTRANK.INC` | Percent rank | Classic / 2010 |
| `PERCENTRANK.EXC` | Percent rank (exclusive) | 2010 |
| `MODE.MULT` | Most frequent values with vertical spill shape | 2010 |
| `MINIFS` / `MAXIFS` | Conditional min / max | 2019 |
| `SUMSQ` | Sum of squares | Classic |
| `GEOMEAN` | Geometric mean | Classic |
| `HARMEAN` | Harmonic mean | Classic |
| `DEVSQ` | Sum of squared deviations | Classic |
| `AVEDEV` | Average absolute deviation | Classic |
| `QUARTILE` / `QUARTILE.INC` | Inclusive quartile | Classic / 2010 |
| `QUARTILE.EXC` | Exclusive quartile | 2010 |

### Financial

| Function | Description | Excel |
|---|---|---|
| `PMT`     | Periodic payment for a loan (`rate, nper, pv, [fv], [type]`) | Classic |
| `FACT`    | Factorial n! | Classic |
| `PERMUT`  | Permutations P(n, k) | Classic |
| `GCD`     | Greatest common divisor (varargs) | Classic |
| `LCM`     | Least common multiple (varargs) | Classic |
| `QUOTIENT` | Integer division (truncated quotient) | Classic |
| `SIGN`    | Sign of a number (−1, 0, or 1) | Classic |
| `FV`   | Future value of an investment | Classic |
| `PV`   | Present value of an investment | Classic |
| `NPER` | Number of periods for an annuity | Classic |
| `RATE` | Interest rate per period (Newton-Raphson) | Classic |
| `IPMT` | Interest portion of a periodic payment | Classic |
| `ISPMT` | Interest payment for a straight-line principal schedule | Classic |
| `PPMT` | Principal portion of a periodic payment | Classic |
| `NPV`  | Net present value (regular cash flows) | Classic |
| `IRR`  | Internal rate of return (regular cash flows) | Classic |
| `MIRR` | Modified internal rate of return | Classic |
| `XNPV` | Net present value (irregular cash flows, date-weighted) | Classic |
| `XIRR` | Internal rate of return (irregular cash flows) | Classic |
| `SLN` | Straight-line depreciation | Classic |
| `SYD` | Sum-of-years' digits depreciation | Classic |
| `DB` | Fixed-declining balance depreciation | Classic |
| `DDB` | Double-declining balance depreciation | Classic |
| `VDB` | Variable declining-balance depreciation with optional straight-line switch | Classic |
| `AMORLINC` | Linear depreciation for an asset purchased during a period | Classic |
| `AMORDEGRC` | Declining-balance depreciation for an asset purchased during a period | Classic |
| `EFFECT` | Effective annual interest rate | Classic |
| `NOMINAL` | Nominal annual interest rate | Classic |
| `RRI` | Equivalent growth interest rate | 2013 |
| `CUMIPMT` / `CUMPRINC` | Cumulative interest / principal paid between periods | 2010 |
| `FVSCHEDULE` | Future value using a sequence of rates | Classic |
| `DOLLARDE` / `DOLLARFR` | Convert fractional dollar quotations | Classic |
| `EUROCONVERT` | Convert fixed legacy EU currencies through the euro | Classic |
| `PDURATION` | Number of periods for a growth investment | 2013 |
| `PRICEDISC` | Price of a discounted security | Classic |
| `DISC` | Discount rate of a security | Classic |
| `RECEIVED` | Amount received at maturity for a discounted security | Classic |
| `YIELDDISC` | Annual yield of a discounted security | Classic |
| `ACCRINT` | Accrued interest for a periodic coupon security | Classic |
| `ACCRINTM` | Accrued interest paid at maturity | Classic |
| `COUPDAYBS` | Days from coupon period start to settlement | Classic |
| `COUPDAYS` | Days in coupon period | Classic |
| `COUPDAYSNC` | Days from settlement to next coupon | Classic |
| `COUPNCD` / `COUPPCD` | Next / previous coupon date | Classic |
| `COUPNUM` | Number of coupons remaining | Classic |
| `INTRATE` | Interest rate for a fully invested security | Classic |
| `PRICEMAT` | Price of a security paying interest at maturity | Classic |
| `YIELDMAT` | Yield of a security paying interest at maturity | Classic |
| `DURATION` | Macaulay duration of a security | Classic |
| `MDURATION` | Modified duration of a security | 2010 |
| `PRICE` | Price of a coupon-bearing security | Classic |
| `YIELD` | Yield of a coupon-bearing security | Classic |
| `ODDFPRICE` / `ODDFYIELD` | Price / yield of a security with an odd first coupon period | Classic |
| `ODDLPRICE` / `ODDLYIELD` | Price / yield of a security with an odd last coupon period | Classic |
| `TBILLPRICE` / `TBILLYIELD` / `TBILLEQ` | Treasury bill price, yield, and equivalent yield | Classic |

### Statistical

| Function | Description | Excel |
|---|---|---|
| `STDEV` / `STDEV.S` | Sample standard deviation | Classic / 2010 |
| `STDEVA` | Sample standard deviation including logical values and text | Classic |
| `STDEVP` / `STDEV.P` | Population standard deviation | Classic / 2010 |
| `STDEVPA` | Population standard deviation including logical values and text | Classic |
| `VARA` | Sample variance including logical values and text | Classic |
| `AVERAGEA` | Average including logical values and text as zero | Classic |
| `MINA` / `MAXA` | Minimum / maximum including logical values and text as zero | Classic |
| `VARPA` | Population variance including logical values and text | Classic |
| `VAR` / `VAR.S` | Sample variance | Classic / 2010 |
| `VARP` / `VAR.P` | Population variance | Classic / 2010 |
| `CORREL` | Pearson correlation coefficient | Classic |
| `PEARSON` | Pearson correlation coefficient (alias) | Classic |
| `SLOPE` | Slope of a linear regression | Classic |
| `INTERCEPT` | Y-intercept of a linear regression | Classic |
| `RSQ` | R-squared of a linear regression | Classic |
| `FORECAST.LINEAR` / `FORECAST` | Linear regression forecast | 2016 / Classic |
| `FORECAST.ETS` | Bounded seasonal forecast for a regular numeric timeline | 2016 |
| `FORECAST.ETS.SEASONALITY` | Detect a bounded repeating seasonality length | 2016 |
| `FORECAST.ETS.CONFINT` | Bounded forecast interval from seasonal-naive residuals | 2016 |
| `FORECAST.ETS.STAT` | Bounded ETS diagnostic metrics (1-8) | 2016 |
| `TREND` | Linear regression predictions, including bounded multi-column `known_x`/`new_x` arrays | Classic |
| `GROWTH` | Exponential regression predictions, including bounded multi-column `known_x`/`new_x` arrays | Classic |
| `LINEST` | Linear regression coefficients and optional statistics, including bounded multi-column `known_x` arrays | Classic |
| `LOGEST` | Exponential regression coefficients and optional statistics, including bounded multi-column `known_x` arrays | Classic |
| `STEYX` | Standard error of predicted y values | Classic |
| `COVARIANCE.S` / `COVAR` | Sample covariance | Classic / 2010 |
| `COVARIANCE.P` | Population covariance | 2010 |
| `FTEST` / `F.TEST` | Two-sample F-test probability for equality of variances | Classic / 2010 |
| `CHITEST` / `CHISQ.TEST` | Chi-square test probability for observed and expected data | Classic / 2010 |
| `MODE` / `MODE.SNGL` / `MODE.MULT` | Most frequent numeric value | Classic / 2010 / 2010 |
| `FREQUENCY` | Frequency distribution over bins with vertical spill shape | Classic |
| `PROB` | Probability of values within inclusive limits | Classic |
| `TRIMMEAN` | Mean after symmetric outlier trimming | Classic |
| `SKEW` | Sample skewness | Classic |
| `SKEW.P` | Population skewness | 2010 |
| `KURT` | Excess sample kurtosis | Classic |
| `NORM.DIST` / `NORMDIST` | Normal distribution CDF or PDF | 2010 / Classic |
| `NORM.INV` / `NORMINV` | Inverse normal distribution | 2010 / Classic |
| `T.DIST` | Student's t-distribution CDF or PDF | 2010 |
| `TDIST` | Legacy one- or two-tailed Student's t right-tail probability | Classic |
| `T.DIST.2T` | Two-tailed Student's t-distribution probability | 2010 |
| `T.DIST.RT` | Right-tailed Student's t-distribution probability | 2010 |
| `T.INV` | Inverse Student's t-distribution | 2010 |
| `T.INV.2T` / `TINV` | Two-tailed inverse Student's t-distribution | 2010 / Classic |
| `TTEST` / `T.TEST` | Student's t-test probability for paired or two-sample data | Classic / 2010 |
| `NORM.S.DIST` / `NORMSDIST` | Standard normal distribution CDF or PDF | 2010 / Classic |
| `NORM.S.INV` / `NORMSINV` | Inverse standard normal distribution | 2010 / Classic |
| `BINOM.DIST` / `BINOMDIST` | Binomial distribution PMF or CDF | 2010 / Classic |
| `BINOM.DIST.RANGE` | Binomial probability over an inclusive success range | 2010 |
| `BINOM.INV` / `CRITBINOM` | Inverse binomial cumulative probability | 2010 / Classic |
| `NEGBINOM.DIST` / `NEGBINOMDIST` | Negative binomial distribution PMF or CDF | 2010 / Classic |
| `HYPGEOM.DIST` / `HYPGEOMDIST` | Hypergeometric distribution PMF or CDF | 2010 / Classic |
| `POISSON.DIST` / `POISSON` | Poisson distribution PMF or CDF | 2010 / Classic |
| `GAMMA` | Gamma function | 2010 |
| `GAMMALN` / `GAMMALN.PRECISE` | Natural logarithm of gamma function | 2010 / 2013 |
| `BETA.DIST` / `BETADIST` | Beta distribution PDF or CDF | 2010 / Classic |
| `BETA.INV` / `BETAINV` | Inverse beta distribution | 2010 / Classic |
| `CHISQ.DIST` / `CHIDIST` | Chi-squared distribution PDF or CDF | 2010 / Classic |
| `F.DIST` / `FDIST` | F distribution PDF or CDF | 2010 / Classic |
| `F.DIST.RT` | Right-tailed F distribution probability | 2010 |
| `F.DIST.2T` | Two-tailed F distribution probability | 2010 |
| `F.INV` / `F.INV.RT` / `FINV` | Inverse F distribution, left/right tail | 2010 / Classic |
| `GAMMA.DIST` / `GAMMADIST` / `GAMMA.INV` / `GAMMAINV` | Gamma distribution and inverse | 2010 / Classic |
| `CHISQ.DIST.RT` | Right-tailed chi-squared probability | 2010 |
| `CHISQ.INV` / `CHISQ.INV.RT` / `CHIINV` | Inverse chi-squared distribution, left/right tail | 2010 / Classic |
| `WEIBULL.DIST` / `WEIBULL` | Weibull distribution PDF or CDF | 2010 / Classic |
| `EXPON.DIST` / `EXPONDIST` | Exponential distribution PDF or CDF | 2010 / Classic |
| `LOGNORM.DIST` / `LOGNORMDIST` | Lognormal distribution PDF or CDF | 2010 / Classic |
| `LOGNORM.INV` / `LOGINV` | Inverse lognormal distribution | 2010 / Classic |
| `FISHER` / `FISHERINV` | Fisher transformation and inverse | Classic |
| `STANDARDIZE` | Convert a value to a standardized z-score | Classic |
| `Z.TEST` / `ZTEST` | One-tailed z-test p-value | 2010 / Classic |
| `CONFIDENCE.NORM` / `CONFIDENCE` | Normal-distribution confidence interval half-width | 2010 / Classic |
| `CONFIDENCE.T` | Student's t confidence interval half-width | 2010 |
| `PHI` | Standard normal probability density | 2013 |
| `GAUSS` | Standard normal CDF minus 0.5 | 2013 |

### Math & Trigonometry

| Function | Description | Excel |
|---|---|---|
| `ABS` | Absolute value | Classic |
| `ISEVEN` / `ISODD` | Test the parity of the truncated integer value | Classic |
| `SQRT` | Square root | Classic |
| `SQRTPI` | Square root of a number multiplied by π | Classic |
| `POWER` | Base raised to an exponent | Classic |
| `EXP` | e raised to a power | Classic |
| `LN` | Natural logarithm | Classic |
| `LOG` / `LOG10` | Logarithm (any base / base 10) | Classic |
| `PI` | Value of π | Classic |
| `SIN` / `COS` / `TAN` | Sine / cosine / tangent | Classic |
| `ASIN` / `ACOS` / `ATAN` / `ATAN2` | Inverse trig functions | Classic |
| `DEGREES` / `RADIANS` | Angle conversion | Classic |
| `FLOOR` / `CEILING` | Round down / up to nearest integer | Classic |
| `FLOOR.MATH` / `CEILING.MATH` | Round down / up to nearest multiple | 2013 |
| `MROUND` | Round to nearest multiple | Classic |
| `EVEN` / `ODD` | Round away from zero to an even / odd integer | Classic |
| `CEILING.PRECISE` / `FLOOR.PRECISE` | Sign-independent multiple rounding | 2010 |
| `ISO.CEILING` / `ECMA.CEILING` / `ISO.FLOOR` | ISO sign-independent multiple rounding aliases | 2010 / Classic |
| `COMBINA` | Combinations with repetitions | 2013 |
| `FACTDOUBLE` | Double factorial | Classic |
| `MULTINOMIAL` | Multinomial coefficient | Classic |
| `PERMUTATIONA` | Permutations with repetitions | 2013 |
| `SUMX2MY2` / `SUMX2PY2` / `SUMXMY2` | Pairwise sums of squares and square differences | Classic |
| `SERIESSUM` | Sum a power series using coefficient values | Classic |
| `SINH` / `COSH` / `TANH` | Hyperbolic sine / cosine / tangent | Classic |
| `ASINH` / `ACOSH` / `ATANH` | Inverse hyperbolic functions | 2013 |
| `SEC` / `SECH` / `CSC` / `CSCH` | Secant / hyperbolic secant / cosecant variants | 2013 |
| `COT` / `COTH` | Cotangent / hyperbolic cotangent | 2013 |
| `ACOT` / `ACOTH` | Inverse cotangent / inverse hyperbolic cotangent | 2013 |

### Engineering

| Function | Description | Excel |
|---|---|---|
| `BESSELJ` | Bessel function of the first kind | Classic |
| `BESSELI` | Modified Bessel function of the first kind | Classic |
| `BESSELY` | Bessel function of the second kind | Classic |
| `BESSELK` | Modified Bessel function of the second kind | Classic |
| `BITAND` / `BITOR` / `BITXOR` | Bitwise AND / OR / XOR for non-negative 48-bit integers | 2013 |
| `BITLSHIFT` / `BITRSHIFT` | Bitwise left / right shift | 2013 |
| `DELTA` | Returns 1 when two numbers are equal | Classic |
| `GESTEP` | Returns 1 when a number is greater than or equal to a step | Classic |
| `ERF` / `ERF.PRECISE` | Error function over one point or an interval | 2010 / 2013 |
| `ERFC` / `ERFC.PRECISE` | Complementary error function | 2010 / 2013 |

| `DEC2BIN` / `DEC2HEX` / `DEC2OCT` | Convert decimal integers to binary / hexadecimal / octal text | Classic |
| `BIN2DEC` / `HEX2DEC` / `OCT2DEC` | Convert binary / hexadecimal / octal text to decimal integers | Classic |
| `BIN2HEX` / `BIN2OCT` | Convert binary text to hexadecimal / octal text | Classic |
| `HEX2BIN` / `HEX2OCT` | Convert hexadecimal text to binary / octal text | Classic |
| `OCT2BIN` / `OCT2HEX` | Convert octal text to binary / hexadecimal text | Classic |
| `CONVERT` | Convert between supported length, mass, time, area, volume, temperature, pressure, energy, power, speed, force, frequency, and information units | Classic |
| `ROMAN` / `ARABIC` | Convert between integers and canonical Roman numerals | Classic |
| `COMPLEX` | Construct a complex number string | Classic |
| `IMREAL` / `IMAGINARY` / `IMARGUMENT` | Extract real / imaginary part or argument of a complex number | Classic |
| `IMABS` | Absolute value of a complex number | Classic |
| `IMSUM` / `IMSUB` | Add / subtract complex numbers | Classic |
| `IMPRODUCT` / `IMDIV` | Multiply / divide complex numbers | Classic |
| `IMCONJUGATE` | Complex conjugate | Classic |
| `IMEXP` / `IMLN` / `IMLOG10` / `IMLOG2` | Complex exponential and logarithms | Classic |
| `IMSQRT` / `IMPOWER` | Complex square root / power | Classic |
| `IMSIN` / `IMCOS` / `IMTAN` | Complex sine / cosine / tangent | Classic |
| `IMSINH` / `IMCOSH` / `IMTANH` | Complex hyperbolic functions | Classic |
| `IMSEC` / `IMCSC` / `IMCOT` | Complex reciprocal trigonometric functions | Classic |
| `IMASIN` / `IMACOS` / `IMATAN` / `IMACOT` | Complex inverse trigonometric functions | Classic |
| `IMASINH` / `IMACOSH` / `IMATANH` | Complex inverse hyperbolic functions | Classic |
| `IMSECH` / `IMCSCH` / `IMCOTH` | Complex reciprocal hyperbolic functions | Classic |

### Logical

| Function | Description | Excel |
|---|---|---|
| `IF` | Conditional scalar or bounded array value with scalar/array branch broadcasting | Classic |
| `AND` / `OR` / `NOT` | Logical operators | Classic |
| `IFERROR` | Fallback on any error | 2007 |
| `IFNA` | Fallback on `#N/A` only | 2013 |
| `TRUE` / `FALSE` | Return the logical constants TRUE / FALSE (zero-argument function form) | Classic |
| `XOR` | Exclusive OR | 2013 |
| `IFS` | Multi-condition scalar or bounded array branch with broadcasting | 2019 |
| `SWITCH` | Switch/case | 2019 |

### Text

| Function | Description | Excel |
|---|---|---|
| `LEFT` / `RIGHT` / `MID` | Extract characters | Classic |
| `LEFTB` / `RIGHTB` / `MIDB` | Extract by DBCS bytes | Classic |
| `LEN` / `LENB` | UTF-16 code-unit count (`LEN("𠮷")` is 2) / DBCS byte count (half-width katakana is 1 byte) | Classic |
| `UPPER` / `LOWER` / `PROPER` | Case conversion | Classic |
| `PHONETIC` | Deterministic source-text fallback when OOXML phonetic runs are unavailable | Classic |
| `TRIM` | Remove extra spaces | Classic |
| `FIND` | Case-sensitive position search | Classic |
| `FINDB` | Case-sensitive byte-position search using DBCS widths | Classic |
| `SEARCH` | Case-insensitive wildcard search | Classic |
| `SEARCHB` | Case-insensitive wildcard search returning a DBCS byte position | Classic |
| `SUBSTITUTE` | Replace by value | Classic |
| `REPLACE` | Replace by position | Classic |
| `REPLACEB` | Replace by DBCS byte position and length | Classic |
| `CONCATENATE` | Concatenate strings (legacy) | Classic |
| `TEXT` | Format a value with an Excel number-format code: sections (`pos;neg;zero;text`) and `[>n]` conditions, `0 # ?`, thousands separator and `,` scaling, `%`, `E+00`, fractions, literals, `[$€-407]`, dates, times, `AM/PM`, elapsed `[h]:mm`, fractional seconds (en-US names), Japanese eras (`g`/`gg`/`ggg`, `e`/`ee`, `[$-ja-JP-x-gannen]` 元年), `aaa`/`aaaa` Japanese weekdays, `G/標準` (General), `[DBNum1]`–`[DBNum3]` kanji and full-width numerals, `上午/下午` and `오전/오후`, and `[$-411]`/`[$-804]`/`[$-404]`/`[$-412]` month and weekday names ([CJK](docs/cjk.md)) | Classic |
| `VALUE` | Parse string to number; full-width digits (`１２３`) count | Classic |
| `EXACT` | Case-sensitive equality | Classic |
| `CHAR` | Character from code point; 128–159 follow Windows-1252 (`CHAR(128)` is `€`) | Classic |
| `CODE` | Code point of first character | Classic |
| `ASC` | Full-width → half-width (DBCS), including voiced and small kana and Japanese punctuation | Classic |
| `JIS` / `DBCS` | Half-width → full-width (DBCS); `ｶﾞ` joins into `ガ` | Classic / 2013 |
| `UNICHAR` | Character from a valid Unicode scalar code point; surrogate and non-integral values return `#VALUE!` | 2013 |
| `UNICODE` | Unicode scalar code point of the first character; an empty string returns `#VALUE!` | 2013 |
| `CONCAT` | Concatenate strings / ranges | 2019 |
| `TEXTJOIN` | Join with delimiter | 2019 |
| `TEXTSPLIT` | Split text into a bounded row/column array with scalar or array delimiters, ignore, match, and pad modes | 2024/365 |
| `TEXTBEFORE` | Extract text before the Nth occurrence of a delimiter | 2024/365 |
| `TEXTAFTER` | Extract text after the Nth occurrence of a delimiter | 2024/365 |
| `VALUETOTEXT` | Convert any value to its text representation | 2024/365 |
| `ARRAYTOTEXT` | Convert a bounded array to deterministic text | 2024/365 |
| `ENCODEURL` | Percent-encode text as UTF-8 for a URL without performing network I/O | 2013 |
| `REGEXTEST` | Test text against a Rust regular expression | 2024/365 |
| `REGEXEXTRACT` | Extract the first, all, or first capture-group matches | 2024/365 |
| `REGEXREPLACE` | Replace all regular-expression matches without I/O | 2024/365 |
| `FILTERXML` | Extract values using a bounded local XML element/attribute XPath subset | 2013 |
| `HYPERLINK` | Return display text for a hyperlink without opening external resources | Classic |
| `REPT` | Repeat a text string N times | Classic |
| `NUMBERVALUE` | Parse number with locale-specific decimal/group separators | 2013 |
| `DETECTLANGUAGE` | Detect a bounded set of languages locally without a translation service; ambiguous text returns `#N/A` | 365 |
| `CLEAN` | Remove non-printing control characters | Classic |
| `T` | Return text or empty text for non-text values | Classic |
| `FIXED` | Format a number with fixed decimal places | Classic |
| `DOLLAR` / `USDOLLAR` | Format a number as currency text | Classic |
| `BAHTTEXT` | Format a number as Thai Baht text | Classic |
| `BASE` | Convert an integer to a string in a base from 2 to 36 | 2013 |
| `DECIMAL` | Convert a base-2-to-36 string to an integer | 2013 |

### Date & Time

| Function | Description | Excel |
|---|---|---|
| `DATE` | Create date serial (Excel epoch) | Classic |
| `TODAY` / `NOW` | Today's date / current datetime | Classic |
| `YEAR` / `MONTH` / `DAY` | Extract date parts | Classic |
| `WEEKDAY` | Day of week (integer return types 1–3 and 11–17) | Classic |
| `DATEDIF` | Difference in Y / M / D / MD / YM / YD | Classic |
| `DATEVALUE` | Parse bounded numeric, English month-name, and ISO date-time strings | Classic |
| `TIME` | Create time serial | Classic |
| `TIMEVALUE` | Parse bounded 24-hour or AM/PM time text | Classic |
| `HOUR` / `MINUTE` / `SECOND` | Extract time parts | Classic |
| `EOMONTH` | Last day of month N months from start | 2007 |
| `EDATE` | Date N months from start | 2007 |
| `NETWORKDAYS` | Workdays between dates (Sat+Sun weekend) | 2007 |
| `WORKDAY` | Date N workdays away (Sat+Sun weekend) | 2007 |
| `NETWORKDAYS.INTL` | Workdays with custom weekend | 2010 |
| `WORKDAY.INTL` | Date N workdays away with custom weekend | 2010 |
| `DAYS` | Days between two dates | 2013 |
| `DAYS360` | Days between dates using 360-day year conventions | Classic |
| `YEARFRAC` | Fraction of a year between two dates | Classic |
| `WEEKNUM` | Week number in a year (integer types 1/2/11-17/21) | Classic |
| `ISOWEEKNUM` | ISO 8601 week number | 2013 |

### Lookup & Reference

| Function | Description | Excel |
|---|---|---|
| `VLOOKUP` / `HLOOKUP` | Exact or ascending sorted approximate vertical / horizontal lookup | Classic |
| `INDEX` | Value or row/column array at an offset; bounded single-range reference form accepts `area_num=1` | Classic |
| `MATCH` | Position of a value in a one-row/one-column array; exact wildcards and validated sorted approximate lookup | Classic |
| `GETPIVOTDATA` | Read a value from a bounded worksheet-rendered PivotTable grid | Classic |
| `CHOOSE` | Choose from list by scalar or bounded array index; selected ranges return arrays for spill evaluation | Classic |
| `INDIRECT` | Evaluate bounded A1 or absolute R1C1 cell/range references from a string | Classic |
| `OFFSET` | Shift a cell/range reference by rows/cols with bounded height/width | Classic |
| `ADDRESS` | Cell address as string (e.g. `"$A$1"`) | Classic |
| `COUNTBLANK` | Count blank cells in a range | Classic |
| `ROW` / `COLUMN` | Row / column number of reference | Classic |
| `ROWS` / `COLUMNS` | Number of rows / columns in a reference | Classic |
| `LOOKUP` | Ascending sorted-vector approximate lookup | Classic |
| `TRANSPOSE` | Transpose rows and columns | Classic |
| `XLOOKUP` | Flexible lookup (exact, wildcard, next-larger, next-smaller; binary search on sorted numeric ranges) | 365/2021 |
| `XMATCH` | Extended one-row/one-column MATCH with exact, wildcard, and binary search modes | 365/2021 |

### Information

| Function | Description | Excel |
|---|---|---|
| `ISBLANK` | Is the value empty? | Classic |
| `ISERROR` / `ISERR` | Is the value an error? | Classic |
| `ISNA` | Is the value #N/A? | Classic |
| `ISNUMBER` | Is the value numeric? | Classic |
| `ISTEXT` | Is the value a string? | Classic |
| `ISLOGICAL` | Is the value a boolean? | Classic |
| `ISNONTEXT` | Is the value not a string? | Classic |
| `ISREF` | Is the expression a reference? | Classic |
| `ISFORMULA` | Test whether a cell or bounded range contains a formula | 2013 |
| `ISOMITTED` | Return `TRUE` for an omitted AST argument or missing higher-order LAMBDA binding; explicit `Empty` remains `FALSE` | 2024/365 |
| `AREAS` | Return the number of areas represented by a reference | Classic |
| `N` | Convert a value to a number | Classic |
| `NA` | Generate an #N/A error value | Classic |
| `TYPE` | Return numeric type code (1=num, 2=text, 4=bool, 16=error, 64=array) | Classic |
| `ERROR.TYPE` | Return numeric code of an error (#NULL!=1 … #N/A=7) | Classic |
| `FORMULATEXT` | Return formula of a cell as text | 2013 |
| `CELL` | Return cell metadata (address, row, col, type, contents, width, …) | Classic |
| `INFO` | Return bounded runtime information (`system`, `osversion`, `release`, `recalc`) | Classic |
| `SHEET` | Return the current bounded worksheet number or a referenced sheet number | 2013 |
| `SHEETS` | Return the current bounded worksheet count or one referenced sheet | 2013 |

### Array / Spill Functions

| Function | Description | Excel |
|---|---|---|
| `FILTER` | Filter array by boolean condition | 365/2021 |
| `UNIQUE` | Unique values from a range | 365/2021 |
| `SORT` | Sort a range or array | 365/2021 |
| `SORTBY` | Sort by one or more external arrays | 365/2021 |
| `SEQUENCE` | Generate a sequence of numbers | 365/2021 |
| `RANDARRAY` | Generate a random number array | 365/2021 |
| `TOCOL` | Convert range/array to a single column with row- or column-major scan | 2024/365 |
| `TOROW` | Convert range/array to a single row with row- or column-major scan | 2024/365 |
| `WRAPCOLS` | Wrap 1D array into multiple columns | 2024/365 |
| `WRAPROWS` | Wrap 1D array into multiple rows | 2024/365 |
| `TAKE` | Take first (or last) N elements from an array | 2024/365 |
| `DROP` | Drop first (or last) N elements from an array | 2024/365 |
| `VSTACK` | Stack arrays vertically (concatenate) | 2024/365 |
| `HSTACK` | Stack arrays horizontally (concatenate) | 2024/365 |
| `CHOOSECOLS` | Select specific columns by 1-based index | 2024/365 |
| `CHOOSEROWS` | Select specific rows by 1-based index | 2024/365 |
| `EXPAND` | Expand an array to a requested rectangle with a padding value | 2024/365 |
| `TRIMRANGE` | Remove blank outer rows and columns from an array | 2024/365 |
| `SINGLE` | Return the first value of a bounded array (implicit intersection) | 365/2021 |
| `ANCHORARRAY` | The spilled array of an anchor cell (`A1#` as stored in the file) | 365/2021 |
| `GROUPBY` | Group one- or multi-column row fields and aggregate one- or multi-column values with bounded built-in, `HSTACK`/`VSTACK` reducer-vector, or single-/multi-argument `LAMBDA` reducers; supports basic headers, grand totals, and subtotals | 2024/365 |
| `PIVOTBY` | Cross-tabulate one- or multi-column row and column keys with bounded built-in, `HSTACK`/`VSTACK` reducer-vector, or single-/multi-argument `LAMBDA` reducers; supports bounded automatic and explicit field headers, multiple value columns, filter, scalar and field-vector sort, grand totals, composite row/column subtotals, and `PERCENTOF` `relative_to` modes | 2024/365 |
| `MAKEARRAY` | Generate an array by calling a LAMBDA with row and column indices | 2024/365 |
| `MUNIT` | Identity matrix | Classic |
| `MMULT` | Matrix multiplication | Classic |
| `MDETERM` | Matrix determinant | Classic |
| `MINVERSE` | Matrix inverse | Classic |

### Lambda & Higher-Order Functions

| Function | Description | Excel |
|---|---|---|
| `LET` | Assign named variables within a formula | 365/2021 |
| `LAMBDA` | Define and directly invoke an anonymous function; missing parameters are tracked for `ISOMITTED` | 365/2021 |
| `MAP` | Apply LAMBDA to each element | 365/2021 |
| `REDUCE` | Reduce array to a single value via LAMBDA | 365/2021 |
| `SCAN` | Cumulative reduce (returns all partial results) | 365/2021 |
| `BYROW` | Apply LAMBDA to each row | 365/2021 |
| `BYCOL` | Apply LAMBDA to each column | 365/2021 |

### Database

| Function | Description | Excel |
|---|---|---|
| `DGET`     | Extract a single value from a database matching criteria | Classic |
| `DSUM`     | Sum values in a filtered database column | Classic |
| `DAVERAGE` | Average values in a filtered database column | Classic |
| `DCOUNT`   | Count numeric values in a filtered database column | Classic |
| `DCOUNTA`  | Count all values in a filtered database column | Classic |
| `DMAX`     | Maximum value in a filtered database column | Classic |
| `DMIN`     | Minimum value in a filtered database column | Classic |
| `DPRODUCT` | Product of numeric values in a filtered database column | Classic |
| `DSTDEV`   | Sample standard deviation of a filtered database column | Classic |
| `DSTDEVP`  | Population standard deviation of a filtered database column | Classic |
| `DVAR`     | Sample variance of a filtered database column | Classic |
| `DVARP`    | Population variance of a filtered database column | Classic |

### External-service boundaries

These official worksheet names are recognized, but the evaluator returns
`#N/A` without evaluating arguments or performing code loading, network I/O, or
live cube/data access.

| Function | Headless behavior |
|---|---|
| `CALL` | Reject external code invocation |
| `REGISTER.ID` | Reject external code registration |
| `CUBEKPIMEMBER` | Reject live cube access |
| `CUBEMEMBER` | Reject live cube access |
| `CUBEMEMBERPROPERTY` | Reject live cube access |
| `CUBERANKEDMEMBER` | Reject live cube access |
| `CUBESET` | Reject live cube access |
| `CUBESETCOUNT` | Reject live cube access |
| `CUBEVALUE` | Reject live cube access |
| `IMAGE` | Reject remote image retrieval |
| `RTD` | Reject live data-server access |
| `STOCKHISTORY` | Reject external market-data access |
| `TRANSLATE` | Return text for bounded same-language identity; reject remote translation |
| `WEBSERVICE` | Reject network access |

---

## Criteria Syntax (COUNTIF / SUMIF / SUMIFS / etc.)

| Criteria | Example | Meaning |
|---|---|---|
| Number | `10` | Exact numeric match |
| String | `"apple"` | Case-insensitive string match |
| Comparison | `">5"`, `"<=10"`, `"<>"` | Numeric comparison |
| Wildcard | `"a*"`, `"?bc"` | `*` = any chars, `?` = one char |

---

## Not Yet Supported

### Excluded (out of scope)

| Function | Reason |
|---|---|
| `IMAGE(source, ...)` | Fetches images from URLs — not applicable in a headless VBA emulator |
| `CALL` | Loads or invokes external code — rejected without code execution |
| `REGISTER.ID` | Loads or invokes external code — rejected without code execution |
| `CUBEKPIMEMBER` | Requires a live OLAP/Data Model connection — rejected without external data |
| `CUBEMEMBER` | Requires a live OLAP/Data Model connection — rejected without external data |
| `CUBEMEMBERPROPERTY` | Requires a live OLAP/Data Model connection — rejected without external data |
| `CUBERANKEDMEMBER` | Requires a live OLAP/Data Model connection — rejected without external data |
| `CUBESET` | Requires a live OLAP/Data Model connection — rejected without external data |
| `CUBESETCOUNT` | Requires a live OLAP/Data Model connection — rejected without external data |
| `CUBEVALUE` | Requires a live OLAP/Data Model connection — rejected without external data |
| `RTD` | Requires a live external service — rejected without network I/O |
| `STOCKHISTORY` | Requires a live external service — rejected without network I/O |
| `TRANSLATE` with different source/target languages | Requires a live external service — rejected without network I/O |
| `WEBSERVICE` | Requires a live external service — rejected without network I/O |

These names are recognized by the formula evaluator and return `#N/A` without
evaluating their arguments. They are intentionally not counted as local
calculation implementations.
