import tempfile
import unittest
from pathlib import Path

import openpyxl
import elixcee


class ImplicitIntersection(unittest.TestCase):
    def test_loaded_scalar_formula_intersects_and_saves(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "input.xlsx"
            output = Path(directory) / "output.xlsx"
            workbook = openpyxl.Workbook()
            sheet = workbook.active
            for row, value in enumerate((3, 6, 9), 1):
                sheet.cell(row, 1, value)
            sheet["B2"] = "=A1:A3*2"
            workbook.save(source)

            vm = elixcee.load_workbook(str(source))
            vm.recalculate()
            self.assertEqual(vm.get_cell(2, 2), 12)
            vm.save_workbook(str(output))
            saved = openpyxl.load_workbook(output, data_only=True)
            self.assertEqual(saved.active["B2"].value, 12)


if __name__ == "__main__":
    unittest.main()
