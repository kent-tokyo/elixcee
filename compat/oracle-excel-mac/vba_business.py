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
CASES_2 = HERE / "vba" / "business-cases-2.json"
RESULTS = HERE / "results" / "vba-business-2026-12-28.jsonl"
RESULTS_2 = HERE / "results" / "vba-business-2-2027-01-01.jsonl"
# Not recorded: `cdec` does not compile in Excel for Mac, and `gen_add_sheet`
# counts the sheets of the runner's own host workbook.
EXPECTED_CASES = 179 + 243

# Differ in both modes.
KNOWN = {
    "sum_dictionary": "Excel for Mac has no Scripting.Dictionary (error 429)",
    "sum_dictionary_textcompare": "Excel for Mac has no Scripting.Dictionary (error 429)",
}
# From business-cases-2.json, still different in both modes.
KNOWN |= {
    "type_typename3": "CInt and CSng report Long and Double",
    "decl_08_date": "a variable declared As Date reports its number type",
    "coll_nested": "an item of a nested Collection cannot be read directly",
    "rng_for_each_rows": "For Each over .Rows visits cells",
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
# The same in business-cases-2.json.
DEFAULT_ONLY |= {
    "txt_len_left_right": "a cell keeps assigned text as text",
    "txt_replace": "a cell keeps assigned text as text",
    "txt_val_str": "a cell keeps assigned text as text",
    "txt_concat_plus": "a cell keeps assigned text as text",
    "txt_mid_variants": "a cell keeps assigned text as text",
    "txt_format_num": "a cell keeps assigned text as text",
    "txt_format_num2": "a cell keeps assigned text as text",
    "txt_format_named": "a cell keeps assigned text as text",
    "num_cbool": "a cell keeps assigned text as text",
    "num_hex_oct": "a cell keeps assigned text as text",
    "num_empty_math": "an unassigned variable is an error",
    "date_overflow": "a cell keeps assigned text as text",
    "date_add": "a cell keeps assigned text as text",
    "date_time": "a cell keeps assigned text as text",
    "date_cdate": "a cell keeps assigned text as text",
    "date_fmt": "a cell keeps assigned text as text",
    "date_eom": "a cell keeps assigned text as text",
    "type_typename": "a small integer literal is a Long",
    "type_vartype": "a small integer literal is a Long",
    "decl_00_integer": "a cell keeps assigned text as text",
    "decl_01_long": "a cell keeps assigned text as text",
    "decl_02_byte": "a cell keeps assigned text as text",
    "decl_03_single": "a cell keeps assigned text as text",
    "decl_04_double": "a cell keeps assigned text as text",
    "decl_05_currency": "a cell keeps assigned text as text",
    "decl_06_boolean": "a cell keeps assigned text as text",
    "decl_07_string": "a cell keeps assigned text as text",
    "decl_09_long": "a cell keeps assigned text as text",
    "decl_10_integer": "a cell keeps assigned text as text",
    "decl_11_currency": "a cell keeps assigned text as text",
    "proc_07": "a cell keeps assigned text as text",
    "flow_10": "a cell keeps assigned text as text",
    "err_sheet_resume": "writing to a missing sheet creates it",
    "err_sheet_goto": "writing to a missing sheet creates it",
    "rng_formula_r1c1": "a cell keeps assigned text as text",
    "rng_formula_fill": "a cell keeps assigned text as text",
    "rng_formula_rel": "a cell keeps assigned text as text",
    "rng_value2": "a cell keeps assigned text as text",
    "rng_numfmt": "a cell keeps assigned text as text",
    "sheet_00": "the first sheet is named sheet1",
    "sheet_03": "the first sheet is named sheet1",
    "month_end_1": "a cell keeps assigned text as text",
    "month_end_2": "a cell keeps assigned text as text",
    "month_end_3": "a cell keeps assigned text as text",
    "month_end_4": "a cell keeps assigned text as text",
    "month_end_5": "a cell keeps assigned text as text",
    "month_end_6": "a cell keeps assigned text as text",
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
    cases = {
        case["id"]: case
        for path in (CASES, CASES_2)
        for case in vba_oracle.load_cases(path)
    }
    observations = []
    for path in (RESULTS, RESULTS_2):
        header, *rows = [
            json.loads(line) for line in path.read_text(encoding="utf-8").splitlines()
        ]
        observations += rows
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
