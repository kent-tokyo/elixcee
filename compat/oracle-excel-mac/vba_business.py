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
CASES_3 = HERE / "vba" / "business-cases-3.json"
CASES_4 = HERE / "vba" / "business-cases-4.json"
RESULTS = HERE / "results" / "vba-business-2026-12-28.jsonl"
RESULTS_2 = HERE / "results" / "vba-business-2-2027-01-01.jsonl"
RESULTS_3 = HERE / "results" / "vba-business-3-2027-01-02.jsonl"
RESULTS_4 = HERE / "results" / "vba-business-4-2027-01-03.jsonl"
# Not recorded: `cdec` does not compile in Excel for Mac, and `gen_add_sheet`
# counts the sheets of the runner's own host workbook. `b3_num2_02` was recorded
# by nobody: Excel stopped at a compile error.
EXPECTED_CASES = 179 + 243 + 287 + 290

# Differ in both modes.
KNOWN = {
    "sum_dictionary": "Excel for Mac has no Scripting.Dictionary (error 429)",
    "sum_dictionary_textcompare": "Excel for Mac has no Scripting.Dictionary (error 429)",
}
# The same in business-cases-4.json, recorded in ja-JP.
KNOWN |= {
    "b4_str_06": "Excel for Mac returns '___' for accented text in a case's source",
    "b4_num_09": "CSng keeps double precision",
    "b4_types_01": "a small integer literal in a Variant is a Long",
    "b4_types_02": "fixed-length strings are not implemented",
    "b4_range_07": "Range.FormulaR1C1 reads back A1 style",
    "b4_range_24": "Excel raises 1004 from Subtotal on the filtered range; elixcee returns the sum",
    "b4_range_25": "a name made by Range.Name is not seen by this formula",
    "b4_range_30": "Union is not implemented as a writable range",
    "b4_wf_016": "Excel for Mac answers #NAME? for this function",
    "b4_wf_017": "Excel for Mac answers #NAME? for this function",
    "b4_wf_067": "an array result in a single cell shows nothing",
    "b4_wf_068": "Excel formats the result cell as currency, so .Value returns four decimals",
    "b4_wf_069": "Excel formats the result cell as currency, so .Value returns four decimals",
    "b4_wf_070": "Excel formats the result cell as currency, so .Value returns four decimals",
    "b4_wf_071": "Excel formats the result cell as currency, so .Value returns four decimals",
    "b4_assign_09": "the ja-JP currency display of typed dollars",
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
    "type_typename3": "CInt and CSng report Long and Double",
    "decl_08_date": "a variable declared As Date reports its number type",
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

# The same in business-cases-3.json.
KNOWN |= {
    "b3_formula_07": "Excel for Mac answers #NAME? for this function",
    "b3_formula_08": "Excel for Mac answers #NAME? for this function",
    "b3_formula_18": "Excel for Mac answers #NAME? for this function",
    "b3_cellf_02": "Excel for Mac answers #NAME? for this function",
    "b3_cellf_03": "Excel for Mac answers #NAME? for this function",
    "b3_table_10": "recorded with cells left over from the previous case",
    "b3_type_03": "Excel for Mac cuts TypeName(Array()) to 'V()'",
    "b3_text2_02": "Excel for Mac returns '___' for accented text in a case's source",
    "b3_type_02": "TypeName(Range(\"A1\")) sees the value, not the Range",
    "b3_err_13": "Integer literals are not multiplied as Integers",
    "b3_arr_06": "a small integer literal is a Long",
    "b3_assignerr_06": "the date 0 is written to the cell as a date, not the number 0",
}
DEFAULT_ONLY |= {
    "b3_assign_05": "a cell keeps assigned text as text",
    "b3_text_00": "differs from Excel with the 1.x defaults",
    "b3_text_02": "differs from Excel with the 1.x defaults",
    "b3_text_03": "differs from Excel with the 1.x defaults",
    "b3_text_10": "differs from Excel with the 1.x defaults",
    "b3_text_11": "differs from Excel with the 1.x defaults",
    "b3_text_12": "differs from Excel with the 1.x defaults",
    "b3_num_09": "differs from Excel with the 1.x defaults",
    "b3_date_04": "differs from Excel with the 1.x defaults",
    "b3_date_06": "differs from Excel with the 1.x defaults",
    "b3_aging_0": "differs from Excel with the 1.x defaults",
    "b3_aging_3": "differs from Excel with the 1.x defaults",
    "b3_table_21": "differs from Excel with the 1.x defaults",
    "b3_type_04": "differs from Excel with the 1.x defaults",
    "b3_decl_04": "differs from Excel with the 1.x defaults",
    "b3_decl_06": "differs from Excel with the 1.x defaults",
    "b3_decl_07": "differs from Excel with the 1.x defaults",
    "b3_decl_09": "differs from Excel with the 1.x defaults",
    "b3_decl_10": "differs from Excel with the 1.x defaults",
    "b3_err_09": "differs from Excel with the 1.x defaults",
    "b3_err_17": "differs from Excel with the 1.x defaults",
    "b3_numfmt_0": "differs from Excel with the 1.x defaults",
    "b3_numfmt_1": "differs from Excel with the 1.x defaults",
    "b3_numfmt_2": "differs from Excel with the 1.x defaults",
    "b3_numfmt_3": "differs from Excel with the 1.x defaults",
    "b3_numfmt_4": "differs from Excel with the 1.x defaults",
    "b3_numfmt_5": "differs from Excel with the 1.x defaults",
    "b3_numfmt_6": "differs from Excel with the 1.x defaults",
    "b3_numfmt_7": "differs from Excel with the 1.x defaults",
    "b3_assign_00": "differs from Excel with the 1.x defaults",
    "b3_assign_01": "differs from Excel with the 1.x defaults",
    "b3_assign_02": "differs from Excel with the 1.x defaults",
    "b3_assign_03": "differs from Excel with the 1.x defaults",
    "b3_assign_04": "differs from Excel with the 1.x defaults",
    "b3_assign_06": "differs from Excel with the 1.x defaults",
    "b3_assign_07": "differs from Excel with the 1.x defaults",
    "b3_assign_08": "differs from Excel with the 1.x defaults",
    "b3_assign_09": "differs from Excel with the 1.x defaults",
    "b3_assign_10": "differs from Excel with the 1.x defaults",
    "b3_assign_11": "differs from Excel with the 1.x defaults",
    "b3_text2_00": "differs from Excel with the 1.x defaults",
    "b3_text2_03": "differs from Excel with the 1.x defaults",
    "b3_text2_04": "differs from Excel with the 1.x defaults",
    "b3_num2_01": "differs from Excel with the 1.x defaults",
    "b3_num2_03": "differs from Excel with the 1.x defaults",
    "b3_coerce_0": "differs from Excel with the 1.x defaults",
    "b3_coerce_1": "differs from Excel with the 1.x defaults",
    "b3_coerce_2": "differs from Excel with the 1.x defaults",
    "b3_coerce_3": "differs from Excel with the 1.x defaults",
    "b3_coerce_4": "differs from Excel with the 1.x defaults",
    "b3_coerce_5": "differs from Excel with the 1.x defaults",
    "b3_coerce_7": "differs from Excel with the 1.x defaults",
    "b3_invoice_0": "differs from Excel with the 1.x defaults",
    "b3_invoice_1": "differs from Excel with the 1.x defaults",
    "b3_invoice_2": "differs from Excel with the 1.x defaults",
    "b3_invoice_3": "differs from Excel with the 1.x defaults",
    "b3_invoice_4": "differs from Excel with the 1.x defaults",
    "b3_invoice_5": "differs from Excel with the 1.x defaults",
    "b3_invoice_6": "differs from Excel with the 1.x defaults",
    "b3_invoice_7": "differs from Excel with the 1.x defaults",
    "b3_cellf_00": "differs from Excel with the 1.x defaults",
    "b3_cellf_01": "differs from Excel with the 1.x defaults",
    "b3_cellf_04": "differs from Excel with the 1.x defaults",
    "b3_cellf_05": "differs from Excel with the 1.x defaults",
    "b3_cellf_06": "differs from Excel with the 1.x defaults",
    "b3_cellf_07": "differs from Excel with the 1.x defaults",
    "b3_cellf_08": "differs from Excel with the 1.x defaults",
    "b3_cellf_09": "differs from Excel with the 1.x defaults",
    "b3_cellf_10": "differs from Excel with the 1.x defaults",
    "b3_cellf_11": "differs from Excel with the 1.x defaults",
    "b3_cellf_12": "differs from Excel with the 1.x defaults",
    "b3_cellf_13": "differs from Excel with the 1.x defaults",
    "b3_cellf_14": "differs from Excel with the 1.x defaults",
    "b3_cellf_15": "differs from Excel with the 1.x defaults",
    "b3_cellf_16": "differs from Excel with the 1.x defaults",
    "b3_cellf_17": "differs from Excel with the 1.x defaults",
    "b3_cellf_18": "differs from Excel with the 1.x defaults",
    "b3_cellf_19": "differs from Excel with the 1.x defaults",
}

# The same in business-cases-4.json.
DEFAULT_ONLY |= {
    "b4_str_00": "differs from Excel with the 1.x defaults",
    "b4_str_07": "differs from Excel with the 1.x defaults",
    "b4_str_08": "differs from Excel with the 1.x defaults",
    "b4_str_09": "differs from Excel with the 1.x defaults",
    "b4_str_10": "differs from Excel with the 1.x defaults",
    "b4_str_11": "differs from Excel with the 1.x defaults",
    "b4_str_14": "differs from Excel with the 1.x defaults",
    "b4_str_15": "differs from Excel with the 1.x defaults",
    "b4_str_16": "differs from Excel with the 1.x defaults",
    "b4_str_20": "differs from Excel with the 1.x defaults",
    "b4_str_21": "differs from Excel with the 1.x defaults",
    "b4_str_22": "differs from Excel with the 1.x defaults",
    "b4_str_23": "differs from Excel with the 1.x defaults",
    "b4_num_11": "differs from Excel with the 1.x defaults",
    "b4_num_12": "differs from Excel with the 1.x defaults",
    "b4_date_08": "differs from Excel with the 1.x defaults",
    "b4_date_11": "differs from Excel with the 1.x defaults",
    "b4_err_11": "differs from Excel with the 1.x defaults",
    "b4_range_05": "differs from Excel with the 1.x defaults",
    "b4_range_06": "differs from Excel with the 1.x defaults",
    "b4_range_08": "differs from Excel with the 1.x defaults",
    "b4_invoice_0": "differs from Excel with the 1.x defaults",
    "b4_invoice_1": "differs from Excel with the 1.x defaults",
    "b4_invoice_2": "differs from Excel with the 1.x defaults",
    "b4_invoice_3": "differs from Excel with the 1.x defaults",
    "b4_invoice_4": "differs from Excel with the 1.x defaults",
    "b4_csv_0": "differs from Excel with the 1.x defaults",
    "b4_csv_1": "differs from Excel with the 1.x defaults",
    "b4_csv_2": "differs from Excel with the 1.x defaults",
    "b4_wf_000": "differs from Excel with the 1.x defaults",
    "b4_wf_001": "differs from Excel with the 1.x defaults",
    "b4_wf_002": "differs from Excel with the 1.x defaults",
    "b4_wf_003": "differs from Excel with the 1.x defaults",
    "b4_wf_004": "differs from Excel with the 1.x defaults",
    "b4_wf_005": "differs from Excel with the 1.x defaults",
    "b4_wf_006": "differs from Excel with the 1.x defaults",
    "b4_wf_007": "differs from Excel with the 1.x defaults",
    "b4_wf_008": "differs from Excel with the 1.x defaults",
    "b4_wf_009": "differs from Excel with the 1.x defaults",
    "b4_wf_010": "differs from Excel with the 1.x defaults",
    "b4_wf_011": "differs from Excel with the 1.x defaults",
    "b4_wf_012": "differs from Excel with the 1.x defaults",
    "b4_wf_013": "differs from Excel with the 1.x defaults",
    "b4_wf_014": "differs from Excel with the 1.x defaults",
    "b4_wf_015": "differs from Excel with the 1.x defaults",
    "b4_wf_018": "differs from Excel with the 1.x defaults",
    "b4_wf_019": "differs from Excel with the 1.x defaults",
    "b4_wf_020": "differs from Excel with the 1.x defaults",
    "b4_wf_021": "differs from Excel with the 1.x defaults",
    "b4_wf_022": "differs from Excel with the 1.x defaults",
    "b4_wf_023": "differs from Excel with the 1.x defaults",
    "b4_wf_024": "differs from Excel with the 1.x defaults",
    "b4_wf_025": "differs from Excel with the 1.x defaults",
    "b4_wf_026": "differs from Excel with the 1.x defaults",
    "b4_wf_027": "differs from Excel with the 1.x defaults",
    "b4_wf_028": "differs from Excel with the 1.x defaults",
    "b4_wf_029": "differs from Excel with the 1.x defaults",
    "b4_wf_030": "differs from Excel with the 1.x defaults",
    "b4_wf_031": "differs from Excel with the 1.x defaults",
    "b4_wf_032": "differs from Excel with the 1.x defaults",
    "b4_wf_033": "differs from Excel with the 1.x defaults",
    "b4_wf_034": "differs from Excel with the 1.x defaults",
    "b4_wf_035": "differs from Excel with the 1.x defaults",
    "b4_wf_036": "differs from Excel with the 1.x defaults",
    "b4_wf_037": "differs from Excel with the 1.x defaults",
    "b4_wf_038": "differs from Excel with the 1.x defaults",
    "b4_wf_039": "differs from Excel with the 1.x defaults",
    "b4_wf_040": "differs from Excel with the 1.x defaults",
    "b4_wf_041": "differs from Excel with the 1.x defaults",
    "b4_wf_042": "differs from Excel with the 1.x defaults",
    "b4_wf_043": "differs from Excel with the 1.x defaults",
    "b4_wf_044": "differs from Excel with the 1.x defaults",
    "b4_wf_045": "differs from Excel with the 1.x defaults",
    "b4_wf_046": "differs from Excel with the 1.x defaults",
    "b4_wf_047": "differs from Excel with the 1.x defaults",
    "b4_wf_048": "differs from Excel with the 1.x defaults",
    "b4_wf_049": "differs from Excel with the 1.x defaults",
    "b4_wf_050": "differs from Excel with the 1.x defaults",
    "b4_wf_051": "differs from Excel with the 1.x defaults",
    "b4_wf_052": "differs from Excel with the 1.x defaults",
    "b4_wf_053": "differs from Excel with the 1.x defaults",
    "b4_wf_054": "differs from Excel with the 1.x defaults",
    "b4_wf_055": "differs from Excel with the 1.x defaults",
    "b4_wf_056": "differs from Excel with the 1.x defaults",
    "b4_wf_057": "differs from Excel with the 1.x defaults",
    "b4_wf_058": "differs from Excel with the 1.x defaults",
    "b4_wf_059": "differs from Excel with the 1.x defaults",
    "b4_wf_060": "differs from Excel with the 1.x defaults",
    "b4_wf_061": "differs from Excel with the 1.x defaults",
    "b4_wf_062": "differs from Excel with the 1.x defaults",
    "b4_wf_063": "differs from Excel with the 1.x defaults",
    "b4_wf_064": "differs from Excel with the 1.x defaults",
    "b4_wf_065": "differs from Excel with the 1.x defaults",
    "b4_wf_066": "differs from Excel with the 1.x defaults",
    "b4_wf_072": "differs from Excel with the 1.x defaults",
    "b4_wf_073": "differs from Excel with the 1.x defaults",
    "b4_wf_074": "differs from Excel with the 1.x defaults",
    "b4_wf_075": "differs from Excel with the 1.x defaults",
    "b4_wf_076": "differs from Excel with the 1.x defaults",
    "b4_wf_077": "differs from Excel with the 1.x defaults",
    "b4_wf_078": "differs from Excel with the 1.x defaults",
    "b4_wf_079": "differs from Excel with the 1.x defaults",
    "b4_wf_080": "differs from Excel with the 1.x defaults",
    "b4_wf_081": "differs from Excel with the 1.x defaults",
    "b4_wf_082": "differs from Excel with the 1.x defaults",
    "b4_wf_083": "differs from Excel with the 1.x defaults",
    "b4_wf_084": "differs from Excel with the 1.x defaults",
    "b4_wf_085": "differs from Excel with the 1.x defaults",
    "b4_wf_086": "differs from Excel with the 1.x defaults",
    "b4_wf_087": "differs from Excel with the 1.x defaults",
    "b4_wf_088": "differs from Excel with the 1.x defaults",
    "b4_wf_089": "differs from Excel with the 1.x defaults",
    "b4_wf_090": "differs from Excel with the 1.x defaults",
    "b4_wf_091": "differs from Excel with the 1.x defaults",
    "b4_wf_092": "differs from Excel with the 1.x defaults",
    "b4_wf_093": "differs from Excel with the 1.x defaults",
    "b4_wf_094": "differs from Excel with the 1.x defaults",
    "b4_assign_00": "differs from Excel with the 1.x defaults",
    "b4_assign_01": "differs from Excel with the 1.x defaults",
    "b4_assign_02": "differs from Excel with the 1.x defaults",
    "b4_assign_03": "differs from Excel with the 1.x defaults",
    "b4_assign_04": "differs from Excel with the 1.x defaults",
    "b4_assign_05": "differs from Excel with the 1.x defaults",
    "b4_assign_06": "differs from Excel with the 1.x defaults",
    "b4_assign_07": "differs from Excel with the 1.x defaults",
    "b4_assign_08": "differs from Excel with the 1.x defaults",
    "b4_assign_10": "differs from Excel with the 1.x defaults",
    "b4_assign_11": "differs from Excel with the 1.x defaults",
    "b4_assign_12": "differs from Excel with the 1.x defaults",
    "b4_assign_14": "differs from Excel with the 1.x defaults",
    "b4_assign_16": "differs from Excel with the 1.x defaults",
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
        for path in (CASES, CASES_2, CASES_3, CASES_4)
        for case in vba_oracle.load_cases(path)
    }
    observations = []
    for path in (RESULTS, RESULTS_2, RESULTS_3, RESULTS_4):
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
