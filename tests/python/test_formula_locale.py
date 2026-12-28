"""Japanese TEXT and DOLLAR as observed in Excel for Mac 16.108."""

import tempfile
from pathlib import Path

import elixcee


def main():
    vm = elixcee.Vm()
    vm.set_sheet("Input")
    vm.set_cell(1, 1, 3999)
    vm.set_sheet("Report")
    vm.set_cell_formula(1, 1, "=DOLLAR(Input!A1)")
    vm.recalculate()
    assert vm.get_cell(1, 1) == "$3,999.00"

    vm.set_formula_locale("ja-JP")
    vm.recalculate()
    assert vm.get_cell(1, 1) == "¥3,999"
    cases = [
        ("=DOLLAR(0.5)", "¥1"),
        ("=DOLLAR(1234.567,2)", "¥1,234.57"),
        ("=DOLLAR(-1234.567,-2)", "¥-1,200"),
        ('=TEXT(5,"標準")', "5"),
        ('=TEXT(5,"[赤]0.0")', "5.0"),
        ('=TEXT(5,"0.0""General""")', "5.0General"),
        ('=TEXT(3999,"[$¥-411]#,##0")', "¥3,999"),
        ('=TEXT(5,"General")', elixcee.ExcelError("#VALUE!")),
        ('=TEXT(5,"0;[Red]0")', elixcee.ExcelError("#VALUE!")),
        ('=TEXT(NA(),"General")', elixcee.ExcelError("#N/A")),
        ("=DOLLAR(-0.01)", "¥-0"),
        ('=TEXT(44000.75,"dddd")', "Thursday"),
        ('=TEXT(44000.75,"aaaa")', "木曜日"),
        ('=TEXT(44000.75,"[$-411]dddd")', "木曜日"),
    ]
    for row, (formula, result) in enumerate(cases, start=2):
        vm.set_cell_formula(row, 1, formula)
        assert vm.get_cell(row, 1) == result, formula

    with tempfile.TemporaryDirectory() as directory:
        saved = str(Path(directory) / "report.xlsx")
        vm.save_workbook(saved)
        reopened = elixcee.load_workbook(saved)
        reopened.set_sheet("Report")
        assert reopened.get_cell(1, 1) == "¥3,999"
        assert reopened.get_cell(9, 1) == elixcee.ExcelError("#VALUE!")
        reopened.recalculate()
        assert reopened.get_cell(1, 1) == "$3,999.00"
        reopened.set_formula_locale("ja-JP")
        reopened.recalculate()
        assert reopened.get_cell(1, 1) == "¥3,999"

    vm.set_formula_locale("en-US")
    vm.recalculate()
    assert vm.get_cell(1, 1) == "$3,999.00"
    assert vm.get_cell(9, 1) == "5"
    assert vm.formula_locale == "en-US"

    assert elixcee.Vm().formula_locale == "en-US"
    assert elixcee.Vm(formula_locale="ja-jp").formula_locale == "ja-JP"
    with tempfile.TemporaryDirectory() as directory:
        saved = str(Path(directory) / "report.xlsx")
        vm.set_formula_locale("ja-JP")
        vm.recalculate()
        vm.save_workbook(saved)
        reopened = elixcee.load_workbook(saved, formula_locale="ja-JP")
        assert reopened.formula_locale == "ja-JP"
        reopened.set_sheet("Report")
        reopened.recalculate()
        assert reopened.get_cell(1, 1) == "¥3,999"
        try:
            elixcee.load_workbook(saved, formula_locale="xx-XX")
        except ValueError:
            pass
        else:
            raise AssertionError("unknown locale was accepted")
    try:
        vm.set_formula_locale("xx-XX")
    except ValueError:
        pass
    else:
        raise AssertionError("unknown locale was accepted")


if __name__ == "__main__":
    main()
