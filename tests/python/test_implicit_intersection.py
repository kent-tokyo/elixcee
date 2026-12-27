import openpyxl
import elixcee


def test_loaded_scalar_formula_intersects_and_saves(tmp_path):
    source = tmp_path / "input.xlsx"
    output = tmp_path / "output.xlsx"
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    for row, value in enumerate((3, 6, 9), 1):
        sheet.cell(row, 1, value)
    sheet["B2"] = "=A1:A3*2"
    workbook.save(source)

    vm = elixcee.load_workbook(str(source))
    vm.recalculate()
    assert vm.get_cell(2, 2) == 12
    vm.save_workbook(str(output))
    assert openpyxl.load_workbook(output, data_only=True).active["B2"].value == 12
