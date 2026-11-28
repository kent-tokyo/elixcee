"""Python-level XLSX read/write benchmark: elixcee vs openpyxl, XlsxWriter, python-calamine.

Each library writes the same rows (an int, a float and a short string per
column triple) and reads the same file back to Python values. Every written
file is read back with python-calamine and compared with the input, and every
reader's result is compared with the input, so a library cannot win by doing
less work. Libraries that are not installed are skipped.

    python -I compat/benchmarks/python_libraries.py --rows 10000 100000 --repeat 3 \
        --json out.json

Timings are wall-clock medians in one process on whatever host runs it; they
are not a dedicated-host measurement.
"""

from __future__ import annotations

import argparse
import gc
import json
import platform
import statistics
import sys
import tempfile
import time
from importlib import metadata
from pathlib import Path
from typing import Any, Callable

COLUMNS = 10


def make_rows(count: int) -> list[list[Any]]:
    rows: list[list[Any]] = [[f"h{c}" for c in range(COLUMNS)]]
    for r in range(count):
        row: list[Any] = []
        for c in range(COLUMNS):
            kind = c % 3
            if kind == 0:
                row.append(r * COLUMNS + c)
            elif kind == 1:
                row.append((r + c) / 8)
            else:
                row.append(f"s{r % 1000}-{c}")
        rows.append(row)
    return rows


def normalise(rows: list[list[Any]]) -> list[list[Any]]:
    """Ints come back as floats from some readers; compare numerically."""
    out = []
    for row in rows:
        out.append([float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else v for v in row])
    return out


# ── writers ─────────────────────────────────────────────────────────────────


def write_elixcee_vm(rows, path):
    import elixcee

    vm = elixcee.Vm()
    last = elixcee.openpyxl.get_column_letter(COLUMNS)
    vm.set_range(f"A1:{last}{len(rows)}", rows)
    vm.save_workbook(str(path))


def write_elixcee_stream(rows, path):
    import elixcee

    with elixcee.create_stream(str(path)) as writer:
        for row in rows:
            writer.append(row)


def write_openpyxl(rows, path):
    import openpyxl

    wb = openpyxl.Workbook()
    ws = wb.active
    for row in rows:
        ws.append(row)
    wb.save(path)


def write_openpyxl_write_only(rows, path):
    import openpyxl

    wb = openpyxl.Workbook(write_only=True)
    ws = wb.create_sheet()
    for row in rows:
        ws.append(row)
    wb.save(path)


def write_xlsxwriter(rows, path):
    import xlsxwriter

    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet()
    for r, row in enumerate(rows):
        ws.write_row(r, 0, row)
    wb.close()


def write_xlsxwriter_constant_memory(rows, path):
    import xlsxwriter

    wb = xlsxwriter.Workbook(str(path), {"constant_memory": True})
    ws = wb.add_worksheet()
    for r, row in enumerate(rows):
        ws.write_row(r, 0, row)
    wb.close()


WRITERS: dict[str, tuple[str, Callable]] = {
    "elixcee (Vm.set_range)": ("elixcee", write_elixcee_vm),
    "elixcee (create_stream)": ("elixcee", write_elixcee_stream),
    "openpyxl": ("openpyxl", write_openpyxl),
    "openpyxl (write_only)": ("openpyxl", write_openpyxl_write_only),
    "XlsxWriter": ("xlsxwriter", write_xlsxwriter),
    "XlsxWriter (constant_memory)": ("xlsxwriter", write_xlsxwriter_constant_memory),
}

# ── readers ─────────────────────────────────────────────────────────────────


def read_elixcee_vm(path, n_rows):
    import elixcee

    vm = elixcee.load_workbook(str(path))
    last = elixcee.openpyxl.get_column_letter(COLUMNS)
    return vm.get_range(f"A1:{last}{n_rows}")


def read_elixcee_values(path, n_rows):
    import elixcee

    return elixcee.read_values(str(path))


def read_elixcee_stream(path, n_rows):
    import elixcee

    return [list(row) for row in elixcee.open_stream(str(path))]


def read_openpyxl(path, n_rows):
    import openpyxl

    wb = openpyxl.load_workbook(path)
    return [list(r) for r in wb.active.iter_rows(values_only=True)]


def read_openpyxl_read_only(path, n_rows):
    import openpyxl

    wb = openpyxl.load_workbook(path, read_only=True)
    rows = [list(r) for r in wb.active.iter_rows(values_only=True)]
    wb.close()
    return rows


def read_calamine(path, n_rows):
    from python_calamine import CalamineWorkbook

    wb = CalamineWorkbook.from_path(str(path))
    return wb.get_sheet_by_index(0).to_python()


READERS: dict[str, tuple[str, Callable]] = {
    "elixcee (read_values)": ("elixcee", read_elixcee_values),
    "elixcee (load_workbook + get_range)": ("elixcee", read_elixcee_vm),
    "elixcee (open_stream)": ("elixcee", read_elixcee_stream),
    "openpyxl": ("openpyxl", read_openpyxl),
    "openpyxl (read_only)": ("openpyxl", read_openpyxl_read_only),
    "python-calamine": ("python_calamine", read_calamine),
}


def available(module: str) -> bool:
    try:
        __import__(module)
    except ImportError:
        return False
    return True


def version(dist: str) -> str | None:
    try:
        return metadata.version(dist)
    except metadata.PackageNotFoundError:
        return None


def timed(fn: Callable, repeat: int) -> tuple[list[float], Any]:
    samples, result = [], None
    for _ in range(repeat):
        gc.collect()
        start = time.perf_counter()
        result = fn()
        samples.append(time.perf_counter() - start)
    return samples, result


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--rows", type=int, nargs="+", default=[10_000, 100_000])
    parser.add_argument("--repeat", type=int, default=3)
    parser.add_argument("--json", type=Path)
    args = parser.parse_args()

    if not available("python_calamine"):
        sys.exit("python-calamine is required to verify the written files")

    report: dict[str, Any] = {
        "platform": platform.platform(),
        "python": platform.python_version(),
        "versions": {
            d: version(d) for d in ("elixcee", "openpyxl", "XlsxWriter", "python-calamine", "lxml")
        },
        "columns": COLUMNS,
        "repeat": args.repeat,
        "results": [],
    }
    with tempfile.TemporaryDirectory() as tmp:
        for n in args.rows:
            rows = make_rows(n)
            expected = normalise(rows)
            source = None
            for name, (module, fn) in WRITERS.items():
                if not available(module):
                    continue
                path = Path(tmp) / f"w-{n}-{len(report['results'])}.xlsx"
                samples, _ = timed(lambda: fn(rows, path), args.repeat)
                assert normalise(read_calamine(path, n + 1)) == expected, f"{name} wrote wrong values"
                if module == "openpyxl" and source is None:
                    source = path  # a neutral file for the readers
                report["results"].append(
                    {"op": "write", "library": name, "rows": n, "cells": (n + 1) * COLUMNS,
                     "median_s": statistics.median(samples), "samples_s": samples}
                )
                print(f"write {n:>7} {name:<32} {statistics.median(samples):8.3f} s", flush=True)
            assert source is not None, "openpyxl is needed to write the reader input"
            for name, (module, fn) in READERS.items():
                if not available(module):
                    continue
                samples, result = timed(lambda: fn(source, n + 1), args.repeat)
                assert normalise(result) == expected, f"{name} read wrong values"
                report["results"].append(
                    {"op": "read", "library": name, "rows": n, "cells": (n + 1) * COLUMNS,
                     "median_s": statistics.median(samples), "samples_s": samples}
                )
                print(f"read  {n:>7} {name:<32} {statistics.median(samples):8.3f} s", flush=True)
    if args.json:
        args.json.write_text(json.dumps(report, indent=2) + "\n")


if __name__ == "__main__":
    main()
