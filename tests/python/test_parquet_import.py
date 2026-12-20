"""Parquet import integration tests against an installed wheel."""

import datetime
import tempfile
import unittest
import zipfile
from unittest.mock import patch
from pathlib import Path

import openpyxl
import pyarrow as pa
import pyarrow.parquet as pq
import elixcee

try:
    import duckdb
except ImportError:
    duckdb = None

from elixcee.parquet import parquet_to_xlsx, xlsx_to_parquet
import elixcee.parquet as parquet_module
from elixcee.jsonl import xlsx_to_jsonl


class ParquetImport(unittest.TestCase):
    def test_export_can_replace_its_source(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "table.xlsx"
            for _ in range(8):
                book = openpyxl.Workbook()
                book.active.append(["value"])
                book.active.append(["日本語"])
                book.save(path)
                xlsx_to_parquet(path, path, sheet="Sheet", cell_range="A1:A2", schema={"value": "string"})
                with path.open("rb") as input_file:
                    self.assertEqual(pq.read_table(input_file).to_pylist(), [{"value": "日本語"}])

    def test_boolean_values_are_not_integers(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "input.xlsx"
            dest = Path(directory) / "output.parquet"
            book = openpyxl.Workbook()
            book.active.append(["value"])
            book.active.append([True])
            book.save(source)
            xlsx_to_parquet(source, dest, sheet="Sheet", cell_range="A1:A2", schema={"value": "bool"})
            self.assertEqual(pq.read_table(dest).to_pylist(), [{"value": True}])
            original = dest.read_bytes()
            with self.assertRaisesRegex(ValueError, "row 2.*expected integer"):
                xlsx_to_parquet(source, dest, sheet="Sheet", cell_range="A1:A2", schema={"value": "int64"})
            self.assertEqual(dest.read_bytes(), original)

    def test_export_publish_failure_preserves_output_and_removes_temporary(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "input.xlsx"
            dest = Path(directory) / "output.parquet"
            book = openpyxl.Workbook()
            book.active.append(["value"])
            book.active.append([1])
            book.save(source)
            dest.write_bytes(b"previous")
            with patch.object(parquet_module.os, "replace", side_effect=OSError("publish failed")):
                with self.assertRaisesRegex(OSError, "publish failed"):
                    xlsx_to_parquet(source, dest, sheet="Sheet", cell_range="A1:A2", schema={"value": "int64"})
            self.assertEqual(dest.read_bytes(), b"previous")
            self.assertEqual(list(Path(directory).glob(".elixcee-*.parquet")), [])

    def test_cancellation_after_first_batch_preserves_outputs(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "input.parquet"
            workbook = Path(directory) / "book.xlsx"
            output = Path(directory) / "output.parquet"
            pq.write_table(pa.table({"value": [1, 2]}), source)
            book = openpyxl.Workbook()
            book.active.append(["value"])
            book.active.append([1])
            book.active.append([2])
            book.save(workbook)
            original = workbook.read_bytes()
            output.write_bytes(b"previous")
            check = parquet_module._check_cancellation
            for direction in ("import", "export"):
                cancellation = elixcee.ReadCancellation()
                calls = []

                def cancel_after_first_row(token):
                    calls.append(1)
                    if len(calls) == (4 if direction == "import" else 2):
                        cancellation.cancel()
                    check(token)

                with self.subTest(direction=direction):
                    with patch.object(parquet_module, "_check_cancellation", side_effect=cancel_after_first_row):
                        with self.assertRaises(InterruptedError):
                            if direction == "import":
                                parquet_to_xlsx(source, workbook, columns=["value"],
                                                batch_size=2, cancellation=cancellation)
                            else:
                                xlsx_to_parquet(workbook, output, sheet="Sheet", cell_range="A1:A3",
                                                schema={"value": "int64"}, batch_size=1,
                                                cancellation=cancellation)
                    self.assertEqual(workbook.read_bytes(), original)
                    self.assertEqual(output.read_bytes(), b"previous")

    def test_pre_cancelled_conversions_preserve_output(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "input.parquet"
            workbook = Path(directory) / "book.xlsx"
            output = Path(directory) / "output.parquet"
            pq.write_table(pa.table({"value": [1]}), source)
            book = openpyxl.Workbook()
            book.active.append(["value"])
            book.active.append([1])
            book.save(workbook)
            original = workbook.read_bytes()
            output.write_bytes(b"previous")
            cancellation = elixcee.ReadCancellation()
            cancellation.cancel()
            with self.assertRaises(InterruptedError):
                parquet_to_xlsx(source, workbook, columns=["value"], cancellation=cancellation)
            self.assertEqual(workbook.read_bytes(), original)
            with self.assertRaises(InterruptedError):
                xlsx_to_parquet(workbook, output, sheet="Sheet", cell_range="A1:A2",
                                schema={"value": "int64"}, cancellation=cancellation)
            self.assertEqual(output.read_bytes(), b"previous")

    def test_large_float_as_integer_has_cell_location_and_preserves_output(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "input.xlsx"
            dest = Path(directory) / "output.parquet"
            book = openpyxl.Workbook()
            book.active.append(["value"])
            book.active.append([1e30])
            book.save(source)
            dest.write_bytes(b"previous")
            with self.assertRaisesRegex(ValueError, "row 2, column 'value'.*precision"):
                xlsx_to_parquet(source, dest, sheet="Sheet", cell_range="A1:A2", schema={"value": "int64"})
            self.assertEqual(dest.read_bytes(), b"previous")

    def test_merged_range_and_bad_headers_preserve_output(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "input.xlsx"
            dest = Path(directory) / "output.parquet"
            book = openpyxl.Workbook()
            sheet = book.active
            sheet.append(["name", "amount"])
            sheet.append(["a", 1])
            sheet.merge_cells("A2:B2")
            book.save(source)
            dest.write_bytes(b"previous")
            with self.assertRaisesRegex(ValueError, "merged"):
                xlsx_to_parquet(source, dest, sheet="Sheet", cell_range="A1:B2",
                                schema={"name": "string", "amount": "int64"})
            self.assertEqual(dest.read_bytes(), b"previous")
            sheet.unmerge_cells("A2:B2")
            sheet["B1"] = "name"
            book.save(source)
            with self.assertRaisesRegex(ValueError, "unique"):
                xlsx_to_parquet(source, dest, sheet="Sheet", cell_range="A1:B2",
                                schema={"name": "string", "amount": "int64"})
            self.assertEqual(dest.read_bytes(), b"previous")

    def test_import_replaces_source_only_after_read_completes(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "table.xlsx"
            pq.write_table(pa.table({"id": ["007", "日本語"]}), path, row_group_size=1)
            parquet_to_xlsx(path, path, columns=["id"], batch_size=1)
            with path.open("rb") as input_file:
                book = openpyxl.load_workbook(input_file)
                self.assertEqual([book.active.cell(row, 1).value for row in (1, 2, 3)],
                                 ["id", "007", "日本語"])
                book.close()

    def test_in_place_import_failure_keeps_source(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "table.xlsx"
            pq.write_table(pa.table({"id": [1, 2**53 + 1]}), path, row_group_size=1)
            original = path.read_bytes()
            with self.assertRaisesRegex(ValueError, "row 3"):
                parquet_to_xlsx(path, path, columns=["id"], batch_size=1)
            self.assertEqual(path.read_bytes(), original)

    def test_header_only_export_keeps_schema(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "input.xlsx"
            dest = Path(directory) / "output.parquet"
            book = openpyxl.Workbook()
            book.active.append(["name", "amount", "day"])
            book.save(source)
            xlsx_to_parquet(source, dest, sheet="Sheet", cell_range="A1:C1",
                            schema={"name": "string", "amount": "int64", "day": "date"})
            result = pq.read_table(dest)
            self.assertEqual(result.num_rows, 0)
            self.assertEqual(result.schema, pa.schema([("name", pa.string()), ("amount", pa.int64()),
                                                      ("day", pa.date32())]))

    def test_timestamp_precision_and_timezone(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "input.parquet"
            dest = Path(directory) / "output.xlsx"
            timestamp = datetime.datetime(2024, 2, 29, 12, 34, 56, 123000)
            pq.write_table(pa.table({"when": pa.array([timestamp], type=pa.timestamp("us"))}), source)
            parquet_to_xlsx(source, dest, columns=["when"])
            with dest.open("rb") as input_file:
                book = openpyxl.load_workbook(input_file)
                cell = book.active["A2"]
                self.assertEqual(cell.value, timestamp)
                self.assertIn(".000", cell.number_format)
                book.close()
            dest.write_bytes(b"previous")
            timestamp = timestamp.replace(microsecond=123456)
            pq.write_table(pa.table({"when": pa.array([timestamp], type=pa.timestamp("us"))}), source)
            with self.assertRaisesRegex(ValueError, "sub-millisecond"):
                parquet_to_xlsx(source, dest, columns=["when"])
            self.assertEqual(dest.read_bytes(), b"previous")
            pq.write_table(pa.table({"when": pa.array([timestamp], type=pa.timestamp("us", tz="UTC"))}), source)
            with self.assertRaisesRegex(ValueError, "unsupported timestamp"):
                parquet_to_xlsx(source, dest, columns=["when"])
            self.assertEqual(dest.read_bytes(), b"previous")

    def test_iso_date_cells_and_reject_time(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "input.xlsx"
            output = Path(directory) / "output.parquet"
            book = openpyxl.Workbook()
            book.iso_dates = True
            book.active.append(["day"])
            book.active.append([datetime.date(2024, 2, 29)])
            book.save(source)
            xlsx_to_parquet(source, output, sheet="Sheet", cell_range="A1:A2", schema={"day": "date"})
            self.assertEqual(pq.read_table(output).to_pylist(), [{"day": datetime.date(2024, 2, 29)}])
            json_output = Path(directory) / "output.jsonl"
            xlsx_to_jsonl(source, json_output, sheet="Sheet", cell_range="A1:A2", date_columns=["day"])
            self.assertEqual(json_output.read_text(), '{"day": "2024-02-29"}\n')
            output.write_bytes(b"previous")
            book.active["A2"] = datetime.datetime(2024, 2, 29, 12, 1)
            book.save(source)
            with self.assertRaisesRegex(ValueError, "time or timezone"):
                xlsx_to_parquet(source, output, sheet="Sheet", cell_range="A1:A2", schema={"day": "date"})
            self.assertEqual(output.read_bytes(), b"previous")
            zoned = Path(directory) / "zoned.xlsx"
            with zipfile.ZipFile(source) as input_zip, zipfile.ZipFile(zoned, "w") as output_zip:
                for entry in input_zip.infolist():
                    data = input_zip.read(entry.filename)
                    if entry.filename == "xl/worksheets/sheet1.xml":
                        data = data.replace(b"2024-02-29T12:01:00", b"2024-02-29T00:00:00Z")
                        self.assertIn(b"2024-02-29T00:00:00Z", data)
                    output_zip.writestr(entry, data)
            with self.assertRaisesRegex(ValueError, "time or timezone"):
                xlsx_to_parquet(zoned, output, sheet="Sheet", cell_range="A1:A2", schema={"day": "date"})
            self.assertEqual(output.read_bytes(), b"previous")

    def test_early_1900_dates_survive_import_and_export(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "input.parquet"
            workbook = Path(directory) / "book.xlsx"
            result = Path(directory) / "result.parquet"
            dates = [datetime.date(1900, 1, 1), datetime.date(1900, 2, 28), datetime.date(1900, 3, 1)]
            pq.write_table(pa.table({"day": dates}), source)
            parquet_to_xlsx(source, workbook, columns=["day"])
            with workbook.open("rb") as input_file:
                readback = openpyxl.load_workbook(input_file)
                sheet = readback.active
                self.assertEqual([sheet.cell(row, 1).value.date() for row in (2, 3, 4)], dates)
                readback.close()
            xlsx_to_parquet(workbook, result, sheet="Sheet1", cell_range="A1:A4", schema={"day": "date"})
            self.assertEqual(pq.read_table(result).column("day").to_pylist(), dates)

    @unittest.skipIf(duckdb is None, "DuckDB is required for independent Parquet verification")
    def test_duckdb_reads_exported_types_and_rows(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "input.xlsx"
            dest = Path(directory) / "output.parquet"
            book = openpyxl.Workbook()
            book.active.append(["id", "day", "amount"])
            book.active.append(["007", datetime.date(2024, 2, 29), 3.5])
            book.active.append(["日本語", datetime.date(2024, 3, 1), 6.5])
            book.save(source)
            xlsx_to_parquet(source, dest, sheet="Sheet", cell_range="A1:C3",
                            schema={"id": "string", "day": "date", "amount": "float64"})
            with duckdb.connect() as connection:
                rows = connection.execute("SELECT * FROM read_parquet(?)", [str(dest)]).fetchall()
                self.assertEqual(rows, [("007", datetime.date(2024, 2, 29), 3.5),
                                        ("日本語", datetime.date(2024, 3, 1), 6.5)])
                columns = connection.execute("DESCRIBE SELECT * FROM read_parquet(?)", [str(dest)]).fetchall()
                self.assertEqual([(column[0], column[1]) for column in columns],
                                 [("id", "VARCHAR"), ("day", "DATE"), ("amount", "DOUBLE")])
                self.assertEqual(connection.execute("SELECT sum(amount) FROM read_parquet(?)", [str(dest)]).fetchone(), (10.0,))

    def test_date_system_and_invalid_dates(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "input.xlsx"
            dest = Path(directory) / "output.parquet"
            book = openpyxl.Workbook()
            book.epoch = openpyxl.utils.datetime.CALENDAR_MAC_1904
            book.active.append(["day"])
            book.active.append([datetime.date(2024, 1, 1)])
            book.save(source)
            with elixcee.open_stream(str(source)) as reader:
                self.assertTrue(reader._date1904)
            xlsx_to_parquet(source, dest, sheet="Sheet", cell_range="A1:A2", schema={"day": "date"})
            self.assertEqual(pq.read_table(dest).to_pylist(), [{"day": datetime.date(2024, 1, 1)}])
            book.epoch = openpyxl.utils.datetime.CALENDAR_WINDOWS_1900
            book.active["A2"] = 60
            book.save(source)
            dest.write_bytes(b"previous")
            with self.assertRaisesRegex(ValueError, "invalid Excel date"):
                xlsx_to_parquet(source, dest, sheet="Sheet", cell_range="A1:A2", schema={"day": "date"})
            self.assertEqual(dest.read_bytes(), b"previous")
            book.active["A2"] = 100.5
            book.save(source)
            with self.assertRaisesRegex(ValueError, "whole-day"):
                xlsx_to_parquet(source, dest, sheet="Sheet", cell_range="A1:A2", schema={"day": "date"})
            self.assertEqual(dest.read_bytes(), b"previous")

    def test_export_schema_dates_and_empty_rows(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "input.xlsx"
            dest = Path(directory) / "output.parquet"
            book = openpyxl.Workbook()
            sheet = book.active
            sheet.title = "Data"
            sheet.append(["id", "day", "amount"])
            sheet.append(["007", datetime.date(2024, 1, 1), 3.5])
            sheet.append([None, None, None])
            sheet.append(["日本語", datetime.date(2024, 1, 2), 5])
            book.save(source)
            xlsx_to_parquet(source, dest, sheet="Data", cell_range="A1:C4",
                            schema={"id": "string", "day": "date", "amount": "float64"}, batch_size=1)
            result = pq.read_table(dest)
            self.assertEqual(result.to_pylist(), [
                {"id": "007", "day": datetime.date(2024, 1, 1), "amount": 3.5},
                {"id": None, "day": None, "amount": None},
                {"id": "日本語", "day": datetime.date(2024, 1, 2), "amount": 5.0},
            ])

    def test_row_groups_column_order_and_cell_types(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "input.parquet"
            dest = Path(directory) / "output.xlsx"
            table = pa.table({"id": ["007", "=1+1", "日本語"],
                              "day": [datetime.date(2024, 1, 1), None, datetime.date(2025, 2, 3)],
                              "amount": [1, 2, 3]})
            pq.write_table(table, source, row_group_size=1)
            parquet_to_xlsx(source, dest, columns=["day", "id", "amount"], batch_size=2)
            with dest.open("rb") as input_file:
                book = openpyxl.load_workbook(input_file, data_only=False)
                sheet = book.active
                self.assertEqual(sheet.max_row, 4)
                self.assertEqual([cell.value for cell in sheet[1]], ["day", "id", "amount"])
                self.assertEqual(sheet["A2"].value.date(), datetime.date(2024, 1, 1))
                self.assertEqual(sheet["B2"].value, "007")
                self.assertEqual(sheet["B3"].value, "=1+1")
                self.assertEqual(sheet["B3"].data_type, "s")
                self.assertEqual(sheet["B4"].value, "日本語")
                self.assertEqual(sheet["C4"].value, 3)
                book.close()

    def test_failure_preserves_existing_destination(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "input.parquet"
            dest = Path(directory) / "output.xlsx"
            pq.write_table(pa.table({"id": [1, 2**53 + 1]}), source)
            dest.write_bytes(b"previous")
            with self.assertRaisesRegex(ValueError, "row 3"):
                parquet_to_xlsx(source, dest, columns=["id"], batch_size=1)
            self.assertEqual(dest.read_bytes(), b"previous")


if __name__ == "__main__":
    unittest.main()
