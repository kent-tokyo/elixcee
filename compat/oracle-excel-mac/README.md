# Excel for Mac oracle runner

`runner.py` drives Microsoft Excel for Mac through `osascript` and compares
it with elixcee. Excel is used only as an oracle. Nothing here edits a
workbook inside Excel and saves it.

Every Excel call runs as a child process with a deadline. If a call hangs (a
modal prompt, a VBE break, an unresponsive Excel), the runner kills Excel,
relaunches it, records that case as `TIMEOUT` and goes on to the next case.

## What runs where

| Step | Where |
|---|---|
| `runner.py formula`, `runner.py reopen` and `runner.py vba` | A Mac with Excel. They write a result JSON file. |
| `test_runner.py` (fake Excel) | Anywhere, including CI. |
| `scripts/check-excel-oracle-results.py` | CI. Checks the shape of every committed result. |
| `scripts/check-ooxml-feature-matrix.py` | CI. A matrix `excel_reopen` status other than `unverified`/`rejected` must cite reopen results. |

## One-time setup on the Mac

1. Install Excel for Mac and open it once, so that it is licensed and signed in.
2. Build elixcee from the checkout you are measuring. Results record the
   commit, so a dirty or mismatched build makes the evidence useless.

   ```sh
   python3 -m venv .venv-oracle
   .venv-oracle/bin/pip install maturin
   VIRTUAL_ENV=$PWD/.venv-oracle .venv-oracle/bin/maturin develop --release --features python
   ```
3. The first run asks for two permissions. Approve both.
   - The terminal may control "Microsoft Excel" and "System Events"
     (System Settings > Privacy & Security > Automation).
   - The terminal may use accessibility (System Settings > Privacy & Security >
     Accessibility). This is required to detect Excel's repair prompt, so
     `reopen` refuses to run without it. `env` reports it as `ui_scripting`.

## Running

```sh
.venv-oracle/bin/python compat/oracle-excel-mac/runner.py env
.venv-oracle/bin/python compat/oracle-excel-mac/runner.py formula \
  --out compat/oracle-excel-mac/results/formula-baseline-$(date +%Y-%m-%d).json
.venv-oracle/bin/python compat/oracle-excel-mac/runner.py reopen \
  --out compat/oracle-excel-mac/results/reopen-$(date +%Y-%m-%d).json
```

`env` prints the record that each result file embeds. It exits with status 1
when it cannot read Excel's version. Use `--only <case id>` to rerun a single
reopen case, and `--timeout` / `--open-wait` to change the deadlines (defaults
60 s per call and 45 s for a workbook to open).

Close other Excel workbooks first. The runner opens and closes its own
workbooks without saving, but a hang recovery kills Excel along with anything
that is unsaved in it.

## Inputs

- `probes/formula-baseline.json` holds the observations in
  `docs/measurements/formula-excel-oracle-2026-09-11.md`, as data. Each
  group creates a fresh workbook, writes its `setup` cells, and puts the
  probes in column Z. Columns AA and AB hold `TYPE()` and `ERROR.TYPE()`, so
  dates, errors and blanks come back exactly instead of as localized text.
  Results are compared with a relative tolerance of 1e-9. Column Z is never
  read directly: on Excel 16.108, reading a range that holds an error value
  broke the Apple Event connection (-609). If a group's call still fails, each
  probe is retried on its own so one bad probe cannot fail the whole group.
- Excel 16.108's AppleScript `formula` setter does not register some newer
  functions (`MAXIFS`, `MINIFS`, `XMATCH`, `TEXTJOIN`, `IFS`; `_xlfn.`,
  `formula local` and `formula2` did not help). Excel then reports `#NAME?`.
  The runner records these as `ORACLE_FAILURE`, never as a mismatch, because
  that value is not Excel's answer to the formula. The same applies to any
  probe that calls one of them, even when the `#NAME?` is hidden
  (`COUNT(SEQUENCE(3))` counts it as 0). The list is
  `APPLESCRIPT_UNREGISTERED` in `runner.py`, plus any single-function probe
  that returns `#NAME?` in the same run.
- Those probes are then retried through an XLSX file. The runner writes the
  group's setup cells and the probes into a minimal workbook, storing newer
  names with the `_xlfn.` prefix that Excel itself writes. Each probe is a
  single-cell array formula, so array arguments are evaluated the way
  dynamic-array Excel does for a scalar result. The workbook asks for a full
  recalculation on load (`fullCalcOnLoad`), and the same helper columns are
  read back. Such cases record `"entry": "xlsx_file"`, and other cases record
  `"applescript"`. Pass `--no-file-entry` to skip the retry. The dependency
  rule applies again after the retry: a function that a single-function
  probe still returns as `#NAME?` from the file makes every probe that calls
  it `ORACLE_FAILURE`. Excel 16.108 (build 412) lacks `MAXIFS`, `MINIFS`,
  `XMATCH`, `TEXTJOIN` and `SEQUENCE` on both paths.
- `reopen-cases.json` lists the reopen cases. Each case copies a pristine
  Excel-authored fixture, edits it with elixcee (cell values, formulas, or
  `add_chart`, optionally with more `series` through `add_chart_series`), runs `mechanical_check.py`, opens the output in Excel, looks
  for a repair prompt, and reads the edited cells back. `features` names the
  `ooxml-feature-matrix.json` rows that the case is evidence for.
  Besides cell edits and `add_chart`, a case can call an authoring method
  with `{"op": "vm_call", "method": ..., "args": [...], "kwargs": {...}}`.
  The allowed methods are `VM_CALL_METHODS` in `runner.py`: freeze panes,
  row height, column width, hyperlinks and comments. `edited_parts` lists the
  parts the call rewrites. A declared worksheet `.rels` is checked to keep
  every original relationship, and each new internal relationship must point
  at an existing part.

Workbooks are opened with `open -a "Microsoft Excel"`, which goes through
Launch Services and grants Excel's sandbox access to the file. An AppleScript
`open` showed a modal "grant file access" panel (`開く`) instead, and that
panel is not a repair prompt. Reopen copies are written under
`compat/oracle-excel-mac/.work/` (ignored by git).

## Verdicts

Formula: `MATCH`, `MISMATCH`, `ELIXCEE_ERROR`, `ORACLE_FAILURE` (Excel did
not answer), and `UNSUPPORTED` (an array result or an undecodable value; it
is not compared).

Reopen: `CLEAN_REOPEN`, `EXCEL_REPAIR_REQUIRED` (a dialog whose text reads as
Excel's repair prompt appeared, or the window title says the workbook was
repaired; any other dialog is an `ORACLE_FAILURE`), `READBACK_MISMATCH`,
`ELIXCEE_ERROR`, `MECHANICAL_CHECK_FAILED`, and `ORACLE_FAILURE`.

## Turning results into matrix evidence

Commit the result file under `results/`. Then set the matrix row's
`excel_reopen` and cite the cases:

```json
"excel_reopen": "supported",
"excel_reopen_evidence": ["compat/oracle-excel-mac/results/reopen-2026-12-01.json#fixture5_chart_image_edit"]
```

`supported` requires every cited case to be `CLEAN_REOPEN`. `warned` must
cite at least one case and should say in `notes` why Excel repaired the file.
`pivot_tables` and `external_links` have no Excel-authored fixture yet, so
they stay `unverified` until one is added to `reopen-cases.json`.

## VBA oracle (`runner.py vba`)

AppleScript cannot add code to a workbook's VBA project, but VBA can add code
to its own project. So `vba` runs each case through a host workbook,
`vba/oracle-host.xlsm`, that holds [`vba/OracleBootstrap.bas`](vba/OracleBootstrap.bas):

1. The runner copies the host into `.work/`, opens it and calls `PingOracle`
   to check that its macros run.
2. For each case it calls `Bootstrap` with the case's source
   (`run VB macro "Bootstrap" arg1 <source>`). Bootstrap clears `Sheet1`,
   adds the source plus a small harness as a new module, and runs the harness
   with `Application.Run`.
3. The harness calls `Scenario` under `On Error GoTo`, in the same module, so
   a runtime error is caught as `Err.Number`. A runtime error that reached
   `Application.Run` would stop in the VBE debugger and block Excel (this is
   what broke the first spike, see `../oracle-excel-com/MACOS_APPLESCRIPT_EXPLORATION.md`).
4. Bootstrap packs the outcome (harness status, error number, and every
   non-empty `Sheet1` cell with its `TypeName`) into `_oracle!A1` as text, and
   the runner reads that cell.

The same source runs in elixcee (`Vm.run`). Outcomes compare by cell values
and by VBA error number, because Excel's `Err.Description` is localized.
Cases that would block unattended Excel (`MsgBox`, `InputBox`, `Stop`, `End`,
`Option Explicit`, and `ReDim` of a fixed-size array, which is a compile error)
are `UNSUPPORTED`. A hung case is killed like any other
call, and the host is reopened.

### Building the host workbook (once)

The host is the one input that elixcee cannot generate, because it needs a
compiled VBA project. Build it in Excel:

1. Excel > Preferences > Security: turn on "Trust access to the VBA project
   object model" (開発者向けのマクロ設定 > VBA プロジェクト オブジェクト モデルへの
   アクセスを信頼する). If macros are disabled with a prompt, the runner
   answers the prompt with "enable" for the host.
2. New workbook. Keep the first sheet named `Sheet1` and add a sheet named
   `_oracle`.
3. Tools > Macro > Visual Basic Editor. File > Import File, choose
   `compat/oracle-excel-mac/vba/OracleBootstrap.bas`. Close the editor.
4. Save as "Excel Macro-Enabled Workbook" to
   `compat/oracle-excel-mac/vba/oracle-host.xlsm`, quit Excel, and commit the
   file.

The committed `vba/oracle-host.xlsm` was instead generated as a file from
`fixture2_vba_macro.xlsm` with the module embedded as source (Excel compiles
it on open), and it works the same way. Rebuild it with the steps above only if
`OracleBootstrap.bas` changes.

### Running it

```sh
.venv-oracle/bin/python compat/oracle-excel-mac/runner.py vba \
  --out compat/oracle-excel-mac/results/vba-semantics-$(date +%Y-%m-%d).json
.venv-oracle/bin/python compat/oracle-excel-mac/runner.py vba \
  --cases compat/oracle-excel-mac/probes/vba-extra.json --expected /dev/null \
  --out compat/oracle-excel-mac/results/vba-extra-$(date +%Y-%m-%d).json
```

The default cases are the 386 in `compat/vba-semantics/cases.json`.
`probes/vba-extra.json` adds date, `Format`, string-comparison and other
built-ins that the semantics suite does not cover, so that Excel's answers
exist before elixcee implements them.

### VBA verdicts

`verdict` compares Excel with elixcee: `MATCH`, `MISMATCH`, `ORACLE_FAILURE`
(the host did not answer, injection failed, or the harness did not finish), and
`UNSUPPORTED`. `excel_vs_expected` compares Excel with the documented answer in
`compat/vba-semantics/expected-results.json`: `AGREES`, `DISAGREES` and
`NOT_COMPARED`. That suite was written from documentation, so `DISAGREES`
means the documented answer is wrong, not elixcee.

### VBA acceptance cases

The [roadmap cases](vba/roadmap-cases.json) cover 40 targeted VBA scenarios for
copy and paste, number and date conversion, error handling, tables, and filters.
All 40 cases match the outcomes recorded in Excel for Mac 16.108 with the
Japanese locale, including the Variant subtype returned by `CCur`. The
[reference outcomes](results/vba-roadmap-2026-12-27.jsonl)
are replayed in wheel CI.

```sh
python compat/oracle-excel-mac/vba_acceptance.py
python compat/oracle-excel-mac/runner.py vba --formula-locale ja-JP \
  --cases compat/oracle-excel-mac/vba/roadmap-cases.json --out vba-roadmap.json
```

These cases measure specific behaviors in an Excel-authored host workbook.
The separate [workbook workflow corpus](../vba-workflows/README.md) covers
end-to-end scenarios with fixture data and saved outputs.

### Public workbook roundtrips

[The manifest](public-reopen-manifest.json) pins public UK government XLSX
files by SHA-256. Download the selected URLs to a local directory using the
manifest's `file` names. With the candidate wheel and openpyxl 3.1.5 installed
in the Python environment, run the no-edit save and reopen check on a Mac with
Excel and accessibility access.

```sh
python compat/oracle-excel-mac/public_reopen.py \
  --manifest compat/oracle-excel-mac/public-reopen-manifest.json \
  --source /path/to/downloads --out public-reopen.jsonl
```

Use `--only SHA256` to run selected workbooks. The runner verifies each digest
and screens active content and external data links before opening the saved
copy. It compares cell values, formulas, cached results, and styles with
openpyxl, then uses the mechanical OOXML checks and reopens the copy in Excel.
`REOPEN_WITH_INHERITED_SOURCE_DEFECT` means the original and saved copy had
identical structural findings while the other comparisons and Excel reopen
passed.

[The recorded run](results/public-reopen-2026-12-27.jsonl) includes per-workbook
counts and the disposition of excluded files. The public suite exercises
passive XLSX files with a no-edit save. VBA project preservation and edited
charts, images, tables and conditional formatting are covered by the
Excel-authored fixtures in [the reopen case manifest](reopen-cases.json).
