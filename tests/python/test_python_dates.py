"""Python dates and times written through the core API.

``Vm.set_cell``/``set_range``/``append_row`` and ``StreamWriter.append`` used
to raise ``TypeError: Unsupported cell value type`` for ``datetime``,
``date``, ``time`` and ``timedelta`` (only the openpyxl and pandas layers
converted them). They are now written as Excel serials with a date number
format, the way Excel and openpyxl store them. Found while checking the
xlwings issue tracker for date/time conversion bugs.

Run against an installed wheel with:
    python -I tests/python/test_python_dates.py
"""

import datetime as dt
import pathlib
import tempfile
import unittest

import elixcee

DT = dt.datetime(2024, 1, 2, 3, 4, 5, 500000)
VALUES = [DT, dt.date(2024, 1, 2), dt.time(12, 30, 15), dt.timedelta(hours=36)]
FORMATS = ["yyyy-mm-dd h:mm:ss", "yyyy-mm-dd", "h:mm:ss", "[h]:mm:ss"]
DT_SERIAL = 45293 + (3 * 3600 + 4 * 60 + 5.5) / 86400


class PythonDates(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = pathlib.Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def assert_row(self, vm, row, reloaded=False):
        self.assertAlmostEqual(vm.get_cell(row, 1), DT_SERIAL, places=9)
        # A loaded file holds plain serials; a fresh write keeps the date.
        self.assertEqual(vm.get_cell(row, 2), 45293 if reloaded else dt.date(2024, 1, 2))
        self.assertAlmostEqual(vm.get_cell(row, 3), 45015 / 86400, places=12)
        self.assertEqual(vm.get_cell(row, 4), 1.5)
        for col, code in enumerate(FORMATS, start=1):
            self.assertEqual(vm.get_cell_number_format(row, col), code)

    def test_vm_writes(self):
        vm = elixcee.Vm()
        vm.set_range("A1:D1", [VALUES])
        self.assertEqual(vm.append_row(VALUES), 2)
        for col, value in enumerate(VALUES, start=1):
            vm.set_cell(3, col, value)
        for row in (1, 2, 3):
            self.assert_row(vm, row)

    def test_existing_date_format_is_kept(self):
        vm = elixcee.Vm()
        vm.set_range("A1", [[1]])
        vm.set_number_format("A1", "dd/mm/yyyy")
        vm.set_range("A1", [[dt.date(2021, 1, 1)]])
        self.assertEqual(vm.get_cell_number_format(1, 1), "dd/mm/yyyy")

    def test_missing_and_aware_values(self):
        vm = elixcee.Vm()
        aware = DT.replace(tzinfo=dt.timezone(dt.timedelta(hours=9)))
        vm.set_range("A1", [[aware]])
        # Wall-clock time, as Excel has no time zones.
        self.assertAlmostEqual(vm.get_cell(1, 1), DT_SERIAL, places=9)
        try:
            import numpy as np
            import pandas as pd
        except ImportError:  # pragma: no cover
            return
        vm.set_range(
            "A2:E2",
            [[pd.Timestamp(DT), pd.NaT, np.datetime64("2024-01-02T03:04:05.5"),
              np.datetime64("NaT"), np.timedelta64(90, "m")]],
        )
        self.assertAlmostEqual(vm.get_cell(2, 1), DT_SERIAL, places=9)
        self.assertIsNone(vm.get_cell(2, 2))
        self.assertAlmostEqual(vm.get_cell(2, 3), DT_SERIAL, places=9)
        self.assertIsNone(vm.get_cell(2, 4))
        self.assertEqual(vm.get_cell(2, 5), 0.0625)

    def test_round_trip_through_openpyxl_and_reload(self):
        vm = elixcee.Vm()
        vm.set_range("A1:D1", [VALUES])
        path = self.dir / "v.xlsx"
        vm.save_workbook(str(path))
        again = elixcee.load_workbook(str(path))
        self.assert_row(again, 1, reloaded=True)
        try:
            import openpyxl
        except ImportError:  # pragma: no cover
            return
        cells = openpyxl.load_workbook(path).active[1]
        self.assertEqual(cells[0].value, DT)
        self.assertEqual(cells[1].value, dt.datetime(2024, 1, 2))
        self.assertEqual(cells[2].value, dt.time(12, 30, 15))
        self.assertEqual(cells[3].value, dt.timedelta(hours=36))

    def test_1904_workbook(self):
        try:
            import openpyxl
            from openpyxl.utils.datetime import CALENDAR_MAC_1904
        except ImportError:  # pragma: no cover
            self.skipTest("openpyxl not installed")
        source = self.dir / "mac.xlsx"
        wb = openpyxl.Workbook()
        wb.epoch = CALENDAR_MAC_1904
        wb.active["A1"] = 1
        wb.save(source)
        vm = elixcee.load_workbook(str(source))
        self.assertTrue(vm.workbook_date1904)
        vm.set_range("A1", [[dt.date(1904, 1, 3)]])
        self.assertEqual(vm.get_cell(1, 1), 2)

    def test_stream_writer(self):
        path = self.dir / "s.xlsx"
        with elixcee.StreamWriter(str(path)) as writer:
            writer.append(VALUES)
            writer.append([1, dt.date(2024, 1, 2)])
        vm = elixcee.load_workbook(str(path))
        self.assert_row(vm, 1, reloaded=True)
        self.assertEqual(vm.get_cell(2, 1), 1)
        self.assertIsNone(vm.get_cell_number_format(2, 1))

    def test_stream_column_format_wins(self):
        path = self.dir / "c.xlsx"
        with elixcee.create_stream(str(path), number_formats=["dd.mm.yyyy hh:mm"]) as writer:
            writer.append([DT, DT])
        vm = elixcee.load_workbook(str(path))
        self.assertEqual(vm.get_cell_number_format(1, 1), "dd.mm.yyyy hh:mm")
        self.assertEqual(vm.get_cell_number_format(1, 2), FORMATS[0])

    def test_before_the_epoch_is_rejected(self):
        vm = elixcee.Vm()
        with self.assertRaises(ValueError):
            vm.set_range("A1", [[dt.date(1899, 1, 1)]])
        with self.assertRaises(TypeError):
            vm.set_range("A1", [[object()]])


if __name__ == "__main__":
    unittest.main()
