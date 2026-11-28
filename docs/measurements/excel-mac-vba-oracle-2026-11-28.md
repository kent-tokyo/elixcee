# Excel for Mac VBA oracle, first run — 2026-11-28

Runner: [`compat/oracle-excel-mac`](../../compat/oracle-excel-mac/README.md), `runner.py vba`.
Host: Excel for Mac 16.108 (build 412), macOS 27.0.1, `ja_JP`. elixcee d0e77db (clean checkout).
Raw results:
[vba-semantics](../../compat/oracle-excel-mac/results/vba-semantics-2026-11-28.json) (386 cases),
[vba-extra](../../compat/oracle-excel-mac/results/vba-extra-2026-11-28.json) (32 cases).

This is the first time elixcee's VBA results have been compared with VBA
running inside Excel. Until now `compat/vba-semantics` compared elixcee with
answers written from the documentation.

## Method

AppleScript cannot add code to a VBA project, so a host workbook
(`vba/oracle-host.xlsm`) carries `OracleBootstrap.bas`. For each case,
`Bootstrap` adds the case's source as a new module plus a harness, runs it,
and packs the written cells and any runtime error number into a cell that the
runner reads. The harness traps runtime errors inside the injected module. The
first spike had hung in the VBE debugger on the first failing case; this run
had no such hang. The host used here was generated as a file, from
`fixture2_vba_macro.xlsm` with the module embedded as source, and Excel
compiled it on open.

## vba-semantics: 345 MATCH, 15 MISMATCH, 21 no answer, 5 not run

| Verdict | Cases |
|---|---|
| MATCH (Excel = elixcee) | 345 |
| MISMATCH | 15 |
| ORACLE_FAILURE (60 s timeout) | 21 |
| UNSUPPORTED (MsgBox, clock-dependent) | 5 |

The suite's documented answers agree with Excel in 350 cases and disagree in 9.

**The 21 timeouts are compile errors or an unexplained `\` problem, not
elixcee results.**

- Six `ReDim`/`ReDim Preserve` cases redimension an array declared with a fixed
  size (`Dim arr(3)`). VBA rejects that at compile time ("Array already
  dimensioned"), and Excel shows that as a modal dialog. elixcee accepts it. The
  runner now skips such cases.
- `Application.WorksheetFunction.Round(2.5)` is missing a required argument.
- All 14 integer-division cases (`7 \ 2`) timed out. Every other operator
  worked, so the `\` character probably does not reach the VBE intact through
  AppleScript on a Japanese system (where 0x5C can be shown as ¥).
  `probes/vba-extra.json` now has diagnostic cases for this.

**MISMATCHes where Excel shows an elixcee bug:**

| Case | Excel | elixcee |
|---|---|---|
| `0 / 0` | runtime error 6 (Overflow) | error 11 (Division by zero) |
| `Left("hello", -1)`, `Right("hello", -1)` | error 5 | `""` |
| `Mid("hello", 0)`, `Mid("hello", -1)` | error 5 | `"hello"` |
| `InStr(0, "hello", "l")` | error 5 | 2 |
| `Abs(Null)` | Null (nothing written) | error 94 |
| `"34" + "6"` (two String Variants) | `"346"` | 40 |
| `TypeName(5)`, `VarType(5)` | `Integer`, 2 | `Long`, 3 |
| Variant `100 < "5"` | True (a numeric Variant sorts before a String Variant) | False |

Writing a String to `Range.Value` makes Excel parse it the way it parses
typed input: `"346"` is stored as the number 346, and `"10:30"` as the time
0.4375. elixcee stores the text. Two MISMATCHes come only from that
difference.

**Differences that depend on the locale or on elixcee's design:**

- `Asc(Chr(256))` is 1 on this Japanese (DBCS) system and `Chr(-1)` raises no
  error. The documented answers (error 5 for both) hold for single-byte
  locales only.
- Reading an undeclared variable without `Option Explicit` gives Empty in VBA.
  elixcee raises "Undefined variable" on purpose, to catch typos.

## vba-extra: 3 MATCH, 29 MISMATCH

These cases cover built-ins that the semantics suite does not. 29 of them
mismatch, and they show missing features rather than wrong arithmetic:

- Not implemented in elixcee: `DateSerial`, `TimeSerial`, `DateAdd`,
  `DateDiff`, `Year`/`Month`/`Day`, `Weekday`, `CDate`, `IsDate`, `StrComp`,
  `InStrRev`, `Space`, `String`, `Hex`, `Oct`, `Exp`, `Log`, `CVErr`, `StrConv`,
  the `Like` operator, and the `vbTextCompare` constants.
- Wrong without an error:
  - Date literals: `#2020-01-02#` evaluates as 2020 − 1 − 2 = 2017. Excel
    gives the date serial 43832.
  - `Replace("aaaa", "a", "b", 1, 2)` ignores the count (`"bbbb"`; Excel gives
    `"bbaa"`).
  - `Format(0.125, "0.0%")` gives `"0.1"`; Excel gives 12.5%.
  - `Dim c As Currency` is a Double in elixcee (`TypeName` is `Double` and
    the cell gets 1.23456). In Excel, `TypeName` is `Currency` and the cell
    read back as 1.23.
- `Format(...)` results that look numeric are stored by Excel as numbers. This
  is the `Range.Value` string conversion described above.

Excel's answers for all of these are now recorded, so each fix can be checked
against them.

## Not covered

- `MsgBox`/`InputBox`, `Stop`, `End` and compile-error cases, which need a
  person at the Excel window.
- Excel for Windows, where locale-dependent results (DBCS `Chr`, date
  parsing) may differ.
