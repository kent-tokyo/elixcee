"""Reading ``.xls`` with elixcee's native reader through the wheel, then
saving as ``.xlsx``.

``tests/fixtures/legacy/sample.xls`` is LibreOffice's BIFF8 export of a small
openpyxl workbook: a ``Data`` sheet with strings, numbers, dates, booleans,
formulas (one of them ``=1/0``) and a merge, a hidden sheet and an empty sheet.
"""

from __future__ import annotations

import datetime as dt
import os
import tempfile

import elixcee
import elixcee.openpyxl as compat

HERE = os.path.dirname(os.path.abspath(__file__))
SAMPLE = os.path.join(HERE, "..", "fixtures", "legacy", "sample.xls")


def main() -> None:
    vm = elixcee.load_workbook(SAMPLE)
    assert vm.sheet_titles() == ["Data", "Hidden", "Empty"], vm.sheet_titles()
    assert vm.sheet_state("Hidden") == "hidden"
    rows = vm.get_range("A1:E4", sheet="Data")
    assert rows[0] == ["name", "qty", "price", "when", "ok"], rows
    assert rows[1][:3] == ["apple", 3, 1.25] and rows[1][4] is True, rows
    assert rows[3][:3] == ["総計", 8, 3.75], rows
    assert "DIV/0" in repr(rows[3][4]), rows
    assert vm.get_range_formulas("B4:C4", sheet="Data") == [["SUM(B2:B3)", "B2*C2"]]
    assert vm.merged_cells(sheet="Data") == ["G1:H2"]

    # Formulas recalculate, and the file saves as .xlsx with its dates formatted.
    vm.set_range("B2", [[10]], sheet="Data")
    vm.recalculate()
    assert vm.get_range("B4", sheet="Data") == [[15]], vm.get_range("B4", sheet="Data")
    with tempfile.TemporaryDirectory() as tmp:
        out = os.path.join(tmp, "converted.xlsx")
        vm.save_workbook(out)
        assert elixcee.validate(out) == [], elixcee.validate(out)
        ws = compat.load_workbook(out)["Data"]
        assert ws["D2"].value == dt.datetime(2024, 1, 15), ws["D2"].value
        assert ws["D3"].value == dt.datetime(2024, 2, 1, 13, 30), ws["D3"].value
        assert ws["B4"].value == "=SUM(B2:B3)", ws["B4"].value

        # And back to .xls, with its formulas.
        back = os.path.join(tmp, "back.xls")
        vm.save_workbook(back)
        again = elixcee.load_workbook(back)
        assert again.get_range("B4", sheet="Data") == [[15]]
        assert again.get_range_formulas("B4:C4", sheet="Data") == [
            ["SUM(B2:B3)", "B2*C2"]
        ]
        assert again.merged_cells(sheet="Data") == ["G1:H2"]

    # The openpyxl-style wrapper and pandas helpers take .xls paths too.
    assert compat.load_workbook(SAMPLE)["Data"]["A2"].value == "apple"
    print("legacy formats ok")


if __name__ == "__main__":
    main()
