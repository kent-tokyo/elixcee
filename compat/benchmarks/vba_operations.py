"""Time VBA, recalculation and file operations in several elixcee versions.

    python3 -I compat/benchmarks/vba_operations.py --rounds 5 --json OUT.json \\
        v1.3.2=/path/to/venv-a/bin/python v1.11.0=/path/to/venv-b/bin/python

Each NAME=PYTHON is an interpreter with one elixcee version installed. Every
round runs each version in a new process, one after another, and each process
times every operation twice. VBA times include parsing the macro. Use it to
compare elixcee builds with each other, not with Excel.
"""

import argparse
import json
import platform
import statistics
import subprocess
import sys
import tempfile
import time
from pathlib import Path

ROWS = 20_000

# Name -> body of Sub Main, run on ROWS rows: A shuffled number, B one of 500
# names, C number, D unique text, E 0-6, F number.
VBA = {
    "Loop: read, compute, write 20,000 cells":
        f"For i = 1 To {ROWS}\nCells(i, 8).Value = Cells(i, 1).Value * 2 + i\nNext i",
    "Read range to array, loop, write back":
        f'v = Range("A1:F{ROWS}").Value\nFor i = 1 To {ROWS}\nv(i, 3) = v(i, 3) * 1.1\nNext i\n'
        f'Range("H1").Resize({ROWS}, 6).Value = v',
    "Dictionary totals by name":
        'Set d = CreateObject("Scripting.Dictionary")\n'
        f"For i = 1 To {ROWS}\nt = Cells(i, 2).Value\nd(t) = d(t) + Cells(i, 3).Value\nNext i",
    "WorksheetFunction.SumIf x 300":
        f'For i = 1 To 300\ns = s + WorksheetFunction.SumIf(Range("B1:B{ROWS}"), '
        f'"name" & i, Range("C1:C{ROWS}"))\nNext i',
    "Application.VLookup x 1,000":
        "For i = 1 To 1000\n"
        f's = s + Application.VLookup(i, Range("A1:C{ROWS}"), 3, False)\nNext i',
    "Range.Find x 500":
        f'For i = 1 To 500\nSet c = Range("D1:D{ROWS}").Find("item " & i * 30, LookAt:=xlWhole)\n'
        "s = s + c.Row\nNext i",
    "Range.Sort":
        f'Range("A1:F{ROWS}").Sort Key1:=Range("A1"), Order1:=xlAscending, Header:=xlNo',
    "Range.Copy x 10":
        f'For i = 1 To 10\nRange("A1:F{ROWS}").Copy Range("H1")\nNext i',
    "Delete matching rows, bottom up":
        f"For i = {ROWS} To 1 Step -1\nIf Cells(i, 5).Value = 3 Then Rows(i).Delete\nNext i",
    "Insert 1,000 rows":
        "For i = 1 To 1000\nRows(i * 2).Insert\nNext i",
    "Format cells one by one":
        "For i = 1 To 5000\nCells(i, 1).Font.Bold = True\n"
        'Cells(i, 3).NumberFormat = "0.00"\nNext i',
    "Write 5,000 formulas, then Calculate":
        'For i = 1 To 5000\nCells(i, 8).Formula = "=A" & i & "*2"\nNext i\nCalculate',
}


def worker():
    import elixcee

    def base():
        vm = elixcee.Vm()
        vm.set_range(f"A1:F{ROWS}", [
            [(r * 7919) % ROWS + 1, f"name{r % 500}", r * 1.5, f"item {r}", r % 7, r * 0.1]
            for r in range(ROWS)])
        return vm

    def formulas():
        vm = base()
        vm.set_cell_formula_batch({
            **{(r, 8): f"=A{r}*2+C{r}" for r in range(1, ROWS + 1)},
            **{(r, 9): f'=IF(E{r}>3,H{r},"")' for r in range(1, ROWS + 1)},
            **{(r, 10): f"=VLOOKUP(A{r},$A$1:$H${ROWS},8,FALSE)" for r in range(1, 2001)},
            **{(r, 11): f"=SUMIF($B$1:$B${ROWS},B{r},$H$1:$H${ROWS})" for r in range(1, 2001)},
        })
        return vm

    def macro(body):
        source = ("Sub Main()\nDim i As Long, s As Double, t As String, v, c, d\n"
                  f"{body}\nEnd Sub\n")
        return lambda vm: vm.run(source, "Main")

    with tempfile.TemporaryDirectory() as directory:
        operations = {name: (base, macro(body)) for name, body in VBA.items()}
        operations["Recalculate 44,000 formulas"] = (formulas, lambda vm: vm.recalculate())
        for ext in ("xlsx", "xlsb", "ods"):
            path = f"{directory}/file.{ext}"
            operations[f"Save .{ext}"] = (base, lambda vm, p=path: vm.save_workbook(p))
            operations[f"Load .{ext}"] = (lambda: None,
                                          lambda _, p=path: elixcee.load_workbook(p))
        result = {}
        for name, (setup, run) in operations.items():
            times = []
            for _ in range(2):
                state = setup()
                start = time.perf_counter()
                try:
                    run(state)
                except Exception as error:  # an older version may lack a feature
                    times = f"fails: {str(error)[:150]}"
                    break
                times.append(time.perf_counter() - start)
            result[name] = times
    print(json.dumps(result))


def main():
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--rounds", type=int, default=5)
    parser.add_argument("--json", type=Path)
    parser.add_argument("versions", nargs="+", metavar="NAME=PYTHON")
    args = parser.parse_args()
    versions = dict(v.split("=", 1) for v in args.versions)
    samples = {}
    for _ in range(args.rounds):
        for name, python in versions.items():
            done = subprocess.run([python, "-I", __file__, "--worker"], check=True,
                                  capture_output=True, text=True)
            for operation, times in json.loads(done.stdout).items():
                slot = samples.setdefault(operation, {})
                if isinstance(times, str):
                    slot[name] = times
                else:
                    slot.setdefault(name, []).extend(times)
    print("| Operation | " + " | ".join(f"{v} (ms)" for v in versions) + " |")
    print("|---|" + "---:|" * len(versions))
    for operation, by_version in samples.items():
        cells = [t if isinstance(t, str) else f"{statistics.median(t) * 1e3:.1f}"
                 for t in (by_version[v] for v in versions)]
        print(f"| {operation} | " + " | ".join(cells) + " |")
    if args.json:
        args.json.write_text(json.dumps({
            "platform": platform.platform(), "rows": ROWS, "rounds": args.rounds,
            "versions": list(versions), "samples_s": samples}, indent=2) + "\n")


if __name__ == "__main__":
    worker() if sys.argv[1:] == ["--worker"] else main()
