"""Time Microsoft Excel, driven by xlwings, on the workloads elixcee is measured on.

    python -I compat/benchmarks/excel_xlwings.py [--rows 100000] [--repeat 5]
        [--json OUT.json]

Needs Excel, `xlwings`, `openpyxl` and the local `elixcee` build. Refuses to run
while Excel is already open, so it never touches someone's workbooks. Excel's
start-up is not timed. Workloads, each checked on every run:

* read: open a file of --rows x 10 values and return them as Python lists
* write: put --rows x 10 values into a new workbook and save it as .xlsx
* edit: open the same file, change A1, save under another name
* recalculate: open the workbook of libreoffice_recalc.py, calculate, read F
"""

import argparse
import importlib.util
import json
import platform
import statistics
import subprocess
import sys
import tempfile
import time
from pathlib import Path

import elixcee
import xlwings as xw

spec = importlib.util.spec_from_file_location(
    "recalc", Path(__file__).with_name("libreoffice_recalc.py"))
recalc = importlib.util.module_from_spec(spec)
spec.loader.exec_module(recalc)

RECALC_ROWS = 20_000


def excel_is_open():
    if sys.platform == "darwin":
        return subprocess.run(["pgrep", "-x", "Microsoft Excel"],
                              capture_output=True).returncode == 0
    return bool(xw.apps.count)


def main():
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--rows", type=int, default=100_000)
    parser.add_argument("--repeat", type=int, default=5)
    parser.add_argument("--json", type=Path)
    args = parser.parse_args()
    if excel_is_open():
        sys.exit("Excel is open; close it first")
    rows = args.rows
    data = [[r * 10 + c if c % 2 else f"text {r % 50}" if c == 0 else r / 8 + c
             for c in range(10)] for r in range(rows)]
    area = f"A1:J{rows}"
    # Excel for Mac may only open files inside its own container without asking.
    container = Path.home() / "Library/Containers/com.microsoft.Excel/Data"
    folder = str(container) if container.is_dir() else None
    with tempfile.TemporaryDirectory(dir=folder) as directory:
        work = Path(directory)
        source, formulas, out = work / "in.xlsx", work / "formulas.xlsx", work / "out.xlsx"
        vm = elixcee.Vm()
        vm.set_range(area, data)
        vm.save_workbook(str(source))
        recalc.make(formulas, RECALC_ROWS)

        def check_f(values):
            assert len(values) == RECALC_ROWS
            assert values[0] == "small" and values[-1] == "big"

        def elixcee_read():
            got = elixcee.read_values(str(source))
            return lambda: check_rows(got)

        def check_rows(got):
            assert len(got) == rows and list(got[-1]) == data[-1], got[-1]

        def elixcee_write():
            vm = elixcee.Vm()
            vm.set_range(area, data)
            vm.save_workbook(str(out))
            return lambda: check_rows(elixcee.read_values(str(out)))

        def elixcee_edit():
            vm = elixcee.load_workbook(str(source))
            vm.set_cell(1, 1, "changed")
            vm.save_workbook(str(out))
            return check_edit

        def check_edit():
            got = elixcee.read_values(str(out))
            assert got[0][0] == "changed"
            check_rows(got)

        def elixcee_recalculate():
            vm = elixcee.load_workbook(str(formulas))
            vm.recalculate()
            got = [row[0] for row in vm.get_range(f"F1:F{RECALC_ROWS}")]
            return lambda: check_f(got)

        app = xw.App(visible=False, add_book=False)
        try:
            app.display_alerts = False
            app.screen_updating = False

            def excel_read():
                book = app.books.open(str(source))
                got = book.sheets[0].range(area).options(chunksize=10_000).value
                book.close()
                return lambda: check_rows(got)

            def excel_write():
                book = app.books.add()
                book.sheets[0].range("A1").options(chunksize=10_000).value = data
                book.save(str(out))
                book.close()
                return lambda: check_rows(elixcee.read_values(str(out)))

            def excel_edit():
                book = app.books.open(str(source))
                book.sheets[0].range("A1").value = "changed"
                book.save(str(out))
                book.close()
                return check_edit

            def excel_recalculate():
                book = app.books.open(str(formulas))
                app.calculate()
                got = book.sheets[0].range(f"F1:F{RECALC_ROWS}").value
                book.close()
                return lambda: check_f(got)

            cases = {
                ("read", "elixcee"): elixcee_read, ("read", "Excel"): excel_read,
                ("write", "elixcee"): elixcee_write, ("write", "Excel"): excel_write,
                ("edit", "elixcee"): elixcee_edit, ("edit", "Excel"): excel_edit,
                ("recalculate", "elixcee"): elixcee_recalculate,
                ("recalculate", "Excel"): excel_recalculate,
            }
            samples = {case: [] for case in cases}
            for _ in range(args.repeat):
                for case, run in cases.items():
                    start = time.perf_counter()
                    check = run()
                    samples[case].append(time.perf_counter() - start)
                    check()
                    out.unlink(missing_ok=True)
            version = str(app.version)
        finally:
            app.quit()
    results = [{"op": op, "engine": engine, "median_s": statistics.median(times),
                "samples_s": times} for (op, engine), times in samples.items()]
    for r in results:
        print(f"{r['op']:12} {r['engine']:8} median {r['median_s']:.3f} s  "
              f"best {min(r['samples_s']):.3f} s")
    if args.json:
        args.json.write_text(json.dumps({
            "platform": platform.platform(), "python": platform.python_version(),
            "excel": version, "xlwings": xw.__version__, "rows": rows,
            "recalc_rows": RECALC_ROWS, "repeat": args.repeat, "results": results,
        }, indent=2) + "\n")


if __name__ == "__main__":
    main()
