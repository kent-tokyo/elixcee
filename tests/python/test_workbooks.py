"""Workbooks.Open works only for workbooks the host passes with Vm.add_workbook."""

import os
import tempfile

import elixcee

MACRO = """Sub Main()
    Dim wb As Workbook
    Set wb = Workbooks.Open("C:\\inbox\\data.xlsx")
    lastRow = wb.Worksheets("Data").Cells(Rows.Count, 1).End(xlUp).Row
    wb.Worksheets("Data").Range("A1:B" & lastRow).Copy ThisWorkbook.Worksheets(1).Range("A1")
    wb.Worksheets("Data").Range("C1").Value = "seen"
    wb.Close SaveChanges:=False
    Range("D1").Value = Workbooks.Count
End Sub
"""


def main():
    with tempfile.TemporaryDirectory() as tmp:
        source = os.path.join(tmp, "data.xlsx")
        writer = elixcee.Vm()
        writer.run(
            'Sub Make()\n    ActiveSheet.Name = "Data"\n'
            '    Range("A1").Value = "id": Range("B1").Value = "name"\n'
            '    Range("A2").Value = 1: Range("B2").Value = "東京"\n'
            '    Range("A3").Value = 2: Range("B3").Value = "大阪"\nEnd Sub\n',
            "Make",
        )
        writer.save_workbook(source)

        vm = elixcee.Vm()
        try:
            vm.run(MACRO, "Main")
        except RuntimeError as error:
            assert "SECURITY" in str(error), error
        else:
            raise AssertionError("Workbooks.Open of an unprovided file must be blocked")

        vm = elixcee.Vm()
        assert vm.add_workbook(source) == "data.xlsx"
        vm.run(MACRO, "Main")
        assert vm.get_cell(3, 2) == "大阪"
        assert vm.get_cell(1, 4) == 1
        cells = vm.workbook_cells("data.xlsx", "Data")
        assert cells[(1, 3)] == "seen", cells
    print("host workbooks ok")


if __name__ == "__main__":
    main()
