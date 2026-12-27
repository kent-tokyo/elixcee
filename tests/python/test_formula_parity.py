"""Compare the installed wheel with the Rust Excel accuracy suite."""

import argparse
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
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--locale", choices=("en-US", "ja-JP"), default="en-US")
    parser.add_argument("--min-matches", type=int, default=0)
    options = parser.parse_args()

    rust = subprocess.run(
        ["cargo", "test", "--locked", "--test", "excel_accuracy", "--",
         "--nocapture", "--test-threads=1"],
        cwd=ROOT,
        env={
            **os.environ,
            "ELIXCEE_EMIT_ACCURACY_PARITY": "1",
            "ELIXCEE_ACCURACY_LOCALE": options.locale,
        },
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
    platform_differences = 0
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
            vm.set_formula_locale(options.locale)
            vm.recalculate()
            vm.set_sheet(sheet)
            books[workbook, sheet] = vm
        python_value = normalize(books[workbook, sheet].get_cell(int(address[1:]), 26))
        rust_value = record["value"]
        excel_matches += record["matches_excel"]
        platform_differences += record["known_platform_difference"]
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
    if excel_matches + platform_differences < options.min_matches:
        raise AssertionError(
            f"{options.locale}: {excel_matches}/{len(cases)} Excel matches, "
            f"{platform_differences} known platform differences, expected floor {options.min_matches}"
        )
    print(
        f"{options.locale}: {len(cases)} cases, {excel_matches} Rust matches with Excel, "
        f"{platform_differences} known platform differences, "
        f"{date_exceptions} documented date conversions"
    )


if __name__ == "__main__":
    main()
