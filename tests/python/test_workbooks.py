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


PASTE_MACRO = """Sub PasteAndCopy()
    Range("A1").Value = 4
    Range("A2").Value = 9
    Range("B1").Formula = "=A1*2"
    Range("B1").NumberFormat = "0.000"
    Range("B1").Copy Destination:=Range("B2")
    Range("B2").Copy
    Range("C2").PasteSpecial Paste:=xlPasteValues
    Range("D2").Value = 17
    Range("D2").PasteSpecial Paste:=xlPasteFormats
End Sub
"""


def assert_paste_roundtrip(folder):
    import openpyxl

    output = os.path.join(folder, "paste.xlsx")
    vm = elixcee.Vm()
    vm.run(PASTE_MACRO, "PasteAndCopy")
    assert vm.get_cell(2, 2) == 18
    vm.save_workbook(output)

    reloaded = elixcee.load_workbook(output)
    assert reloaded.get_cell(2, 2) == 18
    assert reloaded.get_cell(2, 3) == 18
    book = openpyxl.load_workbook(output)
    try:
        sheet = book.active
        assert sheet["B2"].value == "=A2*2"
        assert sheet["B2"].number_format == "0.000"
        assert sheet["C2"].value == 18
        assert sheet["C2"].number_format == "General"
        assert sheet["D2"].value == 17
        assert sheet["D2"].number_format == "0.000"
    finally:
        book.close()


def assert_before_save_event(folder):
    output = os.path.join(folder, "events.xlsx")
    callback = """
Private Sub Workbook_Open()
    Range("A2").Value = "opened"
End Sub

Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, ByRef Cancel As Boolean)
    Range("A3").Value = SaveAsUI
    Range("A4").Value = "checked"
    Cancel = (Range("A1").Value = 0)
End Sub
"""
    vm = elixcee.Vm()
    macro = 'Sub Scenario()\nRange("A1").Value = 1\nEnd Sub\n'
    vm.run_and_save(macro + callback, "Scenario", output, trigger_events=True)
    saved = elixcee.load_workbook(output)
    assert saved.get_cell(2, 1) == "opened"
    assert saved.get_cell(3, 1) is False
    assert saved.get_cell(4, 1) == "checked"

    with open(output, "rb") as workbook:
        before = workbook.read()
    canceled = 'Sub Scenario()\nRange("A1").Value = 0\nEnd Sub\n'
    try:
        vm.run_and_save(canceled + callback, "Scenario", output, trigger_events=True)
    except RuntimeError as error:
        assert "Workbook_BeforeSave" in str(error), error
        assert vm.last_termination_class == "canceled"
    else:
        raise AssertionError("BeforeSave did not cancel publication")
    with open(output, "rb") as workbook:
        assert workbook.read() == before
    assert vm.get_cell(1, 1) == 1

    event_free = elixcee.Vm()
    event_free.run_and_save(canceled + callback, "Scenario", output)
    assert event_free.get_cell(1, 1) == 0
    assert event_free.get_cell(4, 1) is None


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
        assert_paste_roundtrip(tmp)
        assert_before_save_event(tmp)
    print("host workbooks and paste roundtrip ok")


if __name__ == "__main__":
    main()
