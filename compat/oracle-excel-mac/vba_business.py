"""Compare the installed wheel with the VBA business scenarios captured in Excel.

Every scenario runs twice: with elixcee's defaults and with
``Vm.set_excel_compat(True)``. The scenarios listed below are known to differ;
any other difference, and any listed one that now matches, fails the run.
"""

import datetime
import json
from pathlib import Path

import vba_oracle

HERE = Path(__file__).resolve().parent
CASES = HERE / "vba" / "business-cases.json"
RESULTS = HERE / "results" / "vba-business-2026-12-28.jsonl"
# Not recorded: `cdec` does not compile in Excel for Mac, and `gen_add_sheet`
# counts the sheets of the runner's own host workbook.
EXPECTED_CASES = 179

# Differ in both modes.
KNOWN = {
    "sum_dictionary": "Excel for Mac has no Scripting.Dictionary (error 429)",
    "sum_dictionary_textcompare": "Excel for Mac has no Scripting.Dictionary (error 429)",
}
# Differ only with the defaults, which stay as they are until 2.0.
DEFAULT_ONLY = {
    "cur_to_cell": "cells do not keep the Currency type",
    "exp_resume_next": "a cell keeps assigned text as text",
    "exp_isnumeric": "a cell keeps assigned text as text",
    "exp_goto_handler": "a cell keeps assigned text as text",
    "dbl_sum": "a cell keeps assigned text as text",
    "cur_round4": "a cell keeps assigned text as text",
    "cur_mul": "a cell keeps assigned text as text",
    "gen_cell_types": "a cell keeps assigned text as text",
    "gen_number_formats": "a cell keeps assigned text as text",
    "typename": "a small integer literal is a Long",
    "ja_strcomp": "comparison ignores case without Option Compare",
    "err_num_sheet_missing": "writing to a missing sheet creates it",
}


def expected_outcome(row):
    """Excel's outcome, with dates typed without a year moved to this year.

    `gen_cell_types` writes "1/2", which both Excel and elixcee read as
    January 2 of the current year; it was recorded in 2026.
    """
    if row["id"] != "gen_cell_types":
        return row["excel"]
    excel = json.loads(json.dumps(row["excel"]))
    if excel["cells"]["C1"]["value"] != 46024.0:  # 2026-01-02
        raise AssertionError("gen_cell_types: unexpected recorded date")
    # elixcee takes the current date in UTC.
    year = datetime.datetime.now(datetime.timezone.utc).year
    serial = (datetime.date(year, 1, 2) - datetime.date(1899, 12, 30)).days
    excel["cells"]["C1"]["value"] = float(serial)
    return excel


def main():
    cases = {case["id"]: case for case in vba_oracle.load_cases(CASES)}
    header, *observations = [
        json.loads(line) for line in RESULTS.read_text(encoding="utf-8").splitlines()
    ]
    if len(observations) != EXPECTED_CASES or any(row["id"] not in cases for row in observations):
        raise AssertionError("The VBA business cases and reference outcomes have drifted")

    failures = []
    for mode, compat in (("default", False), ("excel-compat", True)):
        known = set(KNOWN) if compat else set(KNOWN) | set(DEFAULT_ONLY)
        matches = 0
        for row in observations:
            case = cases[row["id"]]
            observed = vba_oracle.elixcee_outcome(
                case["vbaSource"], case["entrypoint"], header["formula_locale"], excel_compat=compat
            )
            same, why = vba_oracle.outcomes_match(expected_outcome(row), observed)
            matches += same
            if same and row["id"] in known:
                failures.append(f"{mode} {row['id']}: now matches, remove it from the list")
            elif not same and row["id"] not in known:
                failures.append(f"{mode} {row['id']}: {why}")
        rate = 100 * matches / EXPECTED_CASES
        print(f"{mode}: {matches}/{EXPECTED_CASES} VBA business scenarios match Excel ({rate:.1f}%)")
    if failures:
        raise AssertionError("VBA compatibility changed:\n" + "\n".join(failures))


if __name__ == "__main__":
    main()
