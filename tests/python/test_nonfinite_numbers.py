"""NaN and infinity must never reach a saved file as ``<v>NaN</v>``/``<v>inf</v>``.

XLSX has no text for them, so Excel reports the file as damaged. Every writer
stores the error a spreadsheet would show instead: ``#NUM!`` for NaN and
``#DIV/0!`` for +/-infinity (XlsxWriter's ``nan_inf_to_errors`` mapping).
Found through the xlwings issue tracker (xlwings #32, #17).

Run against an installed wheel with:
    python -I tests/python/test_nonfinite_numbers.py
"""

import math
import pathlib
import re
import tempfile
import unittest
import zipfile

import elixcee

NAN, INF = float("nan"), float("inf")


def sheet_cells(path):
    xml = zipfile.ZipFile(path).read("xl/worksheets/sheet1.xml").decode()
    return dict(re.findall(r'<c r="([A-Z]+\d+)"[^>]*>(?:<f>[^<]*</f>)?<v>([^<]*)</v>', xml)), xml


class NonFiniteNumbers(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = pathlib.Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def check(self, path, expected):
        cells, xml = sheet_cells(path)
        self.assertNotRegex(xml, r"<v>(?i:nan|-?inf)")
        for ref, text in expected.items():
            self.assertEqual(cells.get(ref), text, ref)
            self.assertRegex(xml, rf'<c r="{ref}"[^>]* t="e"')

    def test_vm_save_and_fast_save(self):
        vm = elixcee.Vm()
        vm.set_range("A1:D1", [[NAN, INF, -INF, 1.5]])
        for name, save in (("a.xlsx", vm.save_workbook), ("b.xlsx", vm.save_workbook_fast)):
            path = self.dir / name
            save(str(path))
            self.check(path, {"A1": "#NUM!", "B1": "#DIV/0!", "C1": "#DIV/0!"})
            self.assertEqual(sheet_cells(path)[0]["D1"], "1.5")
            values = elixcee.read_values(str(path))[0]
            self.assertEqual([str(v) for v in values[:3]], ["#NUM!", "#DIV/0!", "#DIV/0!"])

    def test_styled_cell_keeps_its_style(self):
        vm = elixcee.Vm()
        vm.set_range("A1", [[NAN]])
        vm.set_number_format("A1", "0.00")
        path = self.dir / "s.xlsx"
        vm.save_workbook(str(path))
        self.check(path, {"A1": "#NUM!"})
        self.assertRegex(sheet_cells(path)[1], r'<c r="A1" s="\d+" t="e">')

    def test_stream_writer(self):
        path = self.dir / "w.xlsx"
        with elixcee.StreamWriter(str(path)) as writer:
            writer.append([NAN, INF, -INF, 2])
        self.check(path, {"A1": "#NUM!", "B1": "#DIV/0!", "C1": "#DIV/0!"})

    def test_pandas_to_excel(self):
        try:
            import numpy as np
            import pandas as pd
        except ImportError:  # pragma: no cover
            self.skipTest("pandas not installed")
        from elixcee import pandas as epd

        path = self.dir / "p.xlsx"
        frame = pd.DataFrame({"x": [1.0, np.nan, np.inf, -np.inf]})
        epd.to_excel(frame, str(path), index=False)
        # A missing value stays an empty cell (na_rep), infinity an error.
        self.check(path, {"A4": "#DIV/0!", "A5": "#DIV/0!"})
        self.assertNotIn("A3", sheet_cells(path)[0])
        self.assertTrue(math.isfinite(float(sheet_cells(path)[0]["A2"])))


if __name__ == "__main__":
    unittest.main()
