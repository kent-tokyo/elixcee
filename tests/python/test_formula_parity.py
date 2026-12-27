"""Compare the installed wheel with the Rust Excel accuracy suite."""

import datetime
import json
import math
import os
from pathlib import Path
import subprocess

import elixcee


ROOT = Path(__file__).resolve().parents[2]
ACCURACY = ROOT / "compat" / "oracle-excel-mac" / "accuracy"
EXCEL_1900_DATE_STRINGS = {
    ("accuracy-probe.xlsx", "Z401"): ("1900-02-29", 60),
    ("accuracy-probe.xlsx", "Z986"): ("1900-01-00", 0),
}


def normalize(value):
    if isinstance(value, elixcee.ExcelError):
        return {"error": str(value)}
    if isinstance(value, datetime.date):
        serial = (value - datetime.date(1899, 12, 30)).days
        return serial - (value < datetime.date(1900, 3, 1))
    if isinstance(value, list):
        return [normalize(element) for element in value]
    if isinstance(value, float) and not math.isfinite(value):
        return {"nonfinite": "NaN" if math.isnan(value) else str(value)}
    return value


def equal(left, right):
    if type(left) in (int, float) and type(right) in (int, float):
        return math.isclose(left, right, rel_tol=1e-9)
    if type(left) is not type(right):
        return False
    if isinstance(left, list):
        return len(left) == len(right) and all(equal(a, b) for a, b in zip(left, right))
    return left == right


def main():
    rust = subprocess.run(
        ["cargo", "test", "--locked", "--test", "excel_accuracy", "--",
         "--nocapture", "--test-threads=1"],
        cwd=ROOT,
        env={**os.environ, "ELIXCEE_EMIT_ACCURACY_PARITY": "1"},
        stdout=subprocess.PIPE,
        text=True,
        check=False,
    )
    if rust.returncode:
        raise SystemExit(rust.stdout)

    books = {}
    cases = set()
    differences = []
    excel_matches = 0
    date_exceptions = 0
    for line in rust.stdout.splitlines():
        if "ELIXCEE_PARITY " not in line:
            continue
        record = json.loads(line.split("ELIXCEE_PARITY ", 1)[1])
        workbook, sheet, address = (record[key] for key in ("workbook", "sheet", "address"))
        case = (workbook, sheet, address)
        if case in cases:
            raise AssertionError(f"Duplicate accuracy case: {case}")
        cases.add(case)
        if (workbook, sheet) not in books:
            vm = elixcee.load_workbook(str(ACCURACY / workbook))
            vm.recalculate()
            vm.set_sheet(sheet)
            books[workbook, sheet] = vm
        python_value = normalize(books[workbook, sheet].get_cell(int(address[1:]), 26))
        rust_value = record["value"]
        excel_matches += record["matches_excel"]
        if equal(python_value, rust_value):
            continue
        if EXCEL_1900_DATE_STRINGS.get((workbook, address)) == (python_value, rust_value):
            date_exceptions += 1
            continue
        differences.append(f"{workbook} {sheet}!{address}: Rust {rust_value!r}, Python {python_value!r}")
    if len(cases) != 5468 or differences:
        raise AssertionError(
            f"{len(cases)} cases, {len(differences)} parity differences:\n"
            + "\n".join(differences[:50])
        )
    print(f"{len(cases)} cases, {excel_matches} Rust matches with Excel, "
          f"{date_exceptions} documented date conversions")


if __name__ == "__main__":
    main()
