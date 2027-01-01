"""Time a recalculation of one formula workbook in elixcee and in LibreOffice.

    python -I compat/benchmarks/libreoffice_recalc.py [--rows 20000] [--repeat 3]
        [--soffice PATH] [--json OUT.json]

Needs `openpyxl`, the local `elixcee` build and `soffice` on PATH. openpyxl
writes the workbook without cached values, so both engines have to calculate.
Each run reads the file, calculates and writes a CSV; LibreOffice's time
includes starting its process. The CSV values are checked on every run.
"""

import argparse
import csv
import json
import platform
import statistics
import subprocess
import tempfile
import time
from pathlib import Path

import elixcee
import openpyxl


def make(path, rows):
    book = openpyxl.Workbook()
    sheet = book.active
    for r in range(1, rows + 1):
        lookups = r <= rows // 10
        sheet.append([
            r,
            r % 100,
            f"=A{r}*2+B{r}",
            f"=SUMIF($B$1:$B${rows},B{r},$A$1:$A${rows})" if lookups else None,
            f"=VLOOKUP(A{r},$A$1:$C${rows},3,FALSE)" if lookups else None,
            f'=IF(C{r}>100,"big","small")',
        ])
    book.save(path)


def check(path, rows):
    with open(path, newline="") as handle:
        values = list(csv.reader(handle))
    assert len(values) == rows
    r = rows // 20
    row = values[r - 1]
    total = sum(n for n in range(1, rows + 1) if n % 100 == r % 100)
    assert float(row[2]) == r * 2 + r % 100, row
    assert float(row[3]) == total, row
    assert float(row[4]) == r * 2 + r % 100, row
    assert row[5] == ("big" if r * 2 + r % 100 > 100 else "small"), row


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--rows", type=int, default=20_000)
    parser.add_argument("--repeat", type=int, default=3)
    parser.add_argument("--soffice", default="soffice")
    parser.add_argument("--json", type=Path)
    args = parser.parse_args()
    report = {"platform": platform.platform(), "rows": args.rows, "samples_s": {}}
    with tempfile.TemporaryDirectory() as directory:
        work = Path(directory)
        source = work / "in.xlsx"
        make(source, args.rows)

        def run_elixcee():
            vm = elixcee.load_workbook(str(source))
            vm.recalculate()
            out = work / "elixcee.csv"
            with open(out, "w", newline="") as handle:
                csv.writer(handle).writerows(vm.get_range(f"A1:F{args.rows}"))
            return out

        def run_libreoffice():
            subprocess.run(
                [args.soffice, "--headless", "--convert-to", "csv",
                 "--outdir", str(work / "lo"), str(source)],
                check=True,
                capture_output=True,
            )
            return work / "lo" / "in.csv"

        for name, run in [("elixcee", run_elixcee), ("LibreOffice", run_libreoffice)]:
            times = []
            for _ in range(args.repeat):
                start = time.perf_counter()
                out = run()
                times.append(time.perf_counter() - start)
                check(out, args.rows)
                out.unlink()
            report["samples_s"][name] = times
            print(f"{name:12} median {statistics.median(times):.2f} s  "
                  f"best {min(times):.2f} s")
    if args.json:
        version = subprocess.run([args.soffice, "--version"], capture_output=True, text=True)
        report["libreoffice"] = version.stdout.strip()
        args.json.write_text(json.dumps(report, indent=2) + "\n")


if __name__ == "__main__":
    main()
