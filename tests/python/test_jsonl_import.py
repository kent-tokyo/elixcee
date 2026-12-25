"""JSONL import tests against an installed elixcee wheel."""

import tempfile
import unittest
import json
import zipfile
from unittest.mock import patch
from pathlib import Path

import elixcee
import elixcee.jsonl as jsonl
from elixcee.jsonl import jsonl_to_xlsx, xlsx_to_jsonl


class JsonlImport(unittest.TestCase):
    def test_export_can_replace_its_source(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "table.xlsx"
            for _ in range(8):
                with elixcee.create_stream_bounded(str(path)) as writer:
                    writer.append(["value"])
                    writer.append(["日本語"])
                xlsx_to_jsonl(path, path, sheet="Sheet1", cell_range="A1:A2")
                self.assertEqual(json.loads(path.read_text(encoding="utf-8")), {"value": "日本語"})

    def test_export_publish_failure_preserves_output_and_removes_temporary(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "input.xlsx"
            dest = Path(directory) / "output.jsonl"
            with elixcee.create_stream_bounded(str(source)) as writer:
                writer.append(["value"])
                writer.append([1])
            dest.write_bytes(b"previous")
            with patch.object(jsonl.os, "replace", side_effect=OSError("publish failed")):
                with self.assertRaisesRegex(OSError, "publish failed"):
                    xlsx_to_jsonl(source, dest, sheet="Sheet1", cell_range="A1:A2")
            self.assertEqual(dest.read_bytes(), b"previous")
            self.assertEqual(list(Path(directory).glob(".elixcee-*.jsonl")), [])

    def test_cancellation_during_export_preserves_output(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "input.xlsx"
            dest = Path(directory) / "output.jsonl"
            with elixcee.create_stream_bounded(str(source)) as writer:
                writer.append(["value"])
                writer.append([1])
                writer.append([2])
            dest.write_bytes(b"previous")
            cancellation = elixcee.ReadCancellation()
            serialize = jsonl.json.dumps

            def cancel_after_first_record(*args, **kwargs):
                result = serialize(*args, **kwargs)
                cancellation.cancel()
                return result

            with patch.object(jsonl.json, "dumps", side_effect=cancel_after_first_record):
                with self.assertRaises(InterruptedError):
                    xlsx_to_jsonl(source, dest, sheet="Sheet1", cell_range="A1:A3", cancellation=cancellation)
            self.assertEqual(dest.read_bytes(), b"previous")

    def test_cancellation_during_import_preserves_output(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "input.jsonl"
            dest = Path(directory) / "output.xlsx"
            source.write_text('{"value":1}\n{"value":2}\n', encoding="utf-8")
            dest.write_bytes(b"previous")
            cancellation = elixcee.ReadCancellation()
            parse_object = jsonl._object
            calls = []

            def cancel_on_second_record(pairs):
                calls.append(1)
                if len(calls) == 2:
                    cancellation.cancel()
                return parse_object(pairs)

            with patch.object(jsonl, "_object", side_effect=cancel_on_second_record):
                with self.assertRaises(InterruptedError):
                    jsonl_to_xlsx(source, dest, columns=["value"], cancellation=cancellation)
            self.assertEqual(dest.read_bytes(), b"previous")

    def test_pre_cancelled_export_preserves_output(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "input.xlsx"
            dest = Path(directory) / "output.jsonl"
            with elixcee.create_stream_bounded(str(source)) as writer:
                writer.append(["value"])
                writer.append([1])
            dest.write_bytes(b"previous")
            cancellation = elixcee.ReadCancellation()
            cancellation.cancel()
            with self.assertRaises(InterruptedError):
                xlsx_to_jsonl(source, dest, sheet="Sheet1", cell_range="A1:A2", cancellation=cancellation)
            self.assertEqual(dest.read_bytes(), b"previous")

    def test_float_overflow_and_underflow_fail_without_changing_output(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "input.jsonl"
            output = Path(directory) / "output.xlsx"
            for token in ("1e400", "1e-999", "-1e-9999999999999999999999"):
                with self.subTest(token=token):
                    source.write_text('{"value":' + token + '}\n', encoding="utf-8")
                    output.write_bytes(b"previous")
                    with self.assertRaisesRegex(ValueError, "line 1"):
                        jsonl_to_xlsx(source, output, columns=["value"])
                    self.assertEqual(output.read_bytes(), b"previous")
            source.write_text('{"value":-0.0}\n', encoding="utf-8")
            jsonl_to_xlsx(source, output, columns=["value"])
            self.assertEqual(elixcee.load_workbook(str(output)).get_cell(2, 1), 0)

    def test_decimals_a_float_cannot_hold_are_refused(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "input.jsonl"
            output = Path(directory) / "output.xlsx"
            for token in ("9007199254740993.0", "9.007199254740993e15", "1234567890.1234567891"):
                with self.subTest(token=token):
                    source.write_text('{"value":' + token + '}\n', encoding="utf-8")
                    with self.assertRaisesRegex(ValueError, "line 1.*precision"):
                        jsonl_to_xlsx(source, output, columns=["value"])
            for token in ("0.1", "0.10000000000000001", "1e23", "100.0", "9007199254740992.0", "-1.50"):
                with self.subTest(token=token):
                    source.write_text('{"value":' + token + '}\n', encoding="utf-8")
                    jsonl_to_xlsx(source, output, columns=["value"])
                    self.assertEqual(elixcee.load_workbook(str(output)).get_cell(2, 1), float(token))

    def test_import_replaces_source_only_after_read_completes(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "table.xlsx"
            path.write_text('{"value":"first"}\n{"value":"second"}\n', encoding="utf-8")
            jsonl_to_xlsx(path, path, columns=["value"])
            self.assertEqual(elixcee.load_workbook(str(path)).get_range("A1:A3"),
                             [["value"], ["first"], ["second"]])

    def test_in_place_import_failure_keeps_source(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "table.xlsx"
            content = b'{"value":1}\n{"unexpected":2}\n'
            path.write_bytes(content)
            with self.assertRaisesRegex(ValueError, "line 2"):
                jsonl_to_xlsx(path, path, columns=["value"])
            self.assertEqual(path.read_bytes(), content)

    def test_temporary_file_failure_closes_reader(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "input.xlsx"
            with elixcee.create_stream_bounded(str(source)) as writer:
                writer.append(["value"])
                writer.append([1])
            reader = elixcee.open_stream(str(source), include_row_numbers=True, sheet="Sheet1")
            with patch.object(jsonl._native, "open_stream", return_value=reader):
                with patch.object(jsonl.tempfile, "mkstemp", side_effect=OSError("disk full")):
                    with self.assertRaisesRegex(OSError, "disk full"):
                        xlsx_to_jsonl(source, Path(directory) / "output.jsonl",
                                      sheet="Sheet1", cell_range="A1:A2")
            self.assertTrue(reader.closed)

    def test_streaming_matches_workbook_recalculation_for_values(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "input.xlsx"
            streamed = Path(directory) / "streamed.jsonl"
            recalculated = Path(directory) / "recalculated.jsonl"
            with elixcee.create_stream_bounded(str(source)) as writer:
                writer.append(["id", "value"])
                writer.append(["", 5])
                writer.append([None, None])
                writer.append(["日本語", 2.5])
            with patch.object(jsonl._native, "load_workbook", side_effect=AssertionError("VM used")):
                xlsx_to_jsonl(source, streamed, sheet="Sheet1", cell_range="A1:B5")
            xlsx_to_jsonl(source, recalculated, sheet="Sheet1", cell_range="A1:B5", recalculate=True)
            self.assertEqual(streamed.read_bytes(), recalculated.read_bytes())

    def test_empty_string_and_null_remain_distinct(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "input.jsonl"
            book = Path(directory) / "book.xlsx"
            output = Path(directory) / "output.jsonl"
            source.write_text('{"value":""}\n{"value":null}\n', encoding="utf-8")
            jsonl_to_xlsx(source, book, columns=["value"])
            self.assertEqual(elixcee.load_workbook(str(book)).get_range("A2:A3"), [[""], [None]])
            self.assertEqual(list(elixcee.open_stream(str(book)))[1][0], "")
            xlsx_to_jsonl(book, output, sheet="Sheet1", cell_range="A1:A3")
            self.assertEqual([json.loads(line) for line in output.read_text().splitlines()],
                             [{"value": ""}, {"value": None}])

    def test_missing_shared_formula_cache_fails(self):
        with tempfile.TemporaryDirectory() as directory:
            original = Path(directory) / "original.xlsx"
            source = Path(directory) / "input.xlsx"
            output = Path(directory) / "output.jsonl"
            with elixcee.create_stream_bounded(str(original)) as writer:
                writer.append(["value"])
                writer.append([1])
                writer.append([2])
            with zipfile.ZipFile(original) as input_zip, zipfile.ZipFile(source, "w") as output_zip:
                for entry in input_zip.infolist():
                    data = input_zip.read(entry.filename)
                    if entry.filename == "xl/worksheets/sheet1.xml":
                        data = data.replace(b'<c r="A2"><v>1</v></c>',
                                            b'<c r="A2"><f t="shared" ref="A2:A3" si="0">1+1</f><v>2</v></c>')
                        data = data.replace(b'<c r="A3"><v>2</v></c>',
                                            b'<c r="A3"><f t="shared" si="0"/></c>')
                        self.assertIn(b'<f t="shared" si="0"/>', data)
                    output_zip.writestr(entry, data)
            output.write_bytes(b"previous")
            with self.assertRaisesRegex(ValueError, "A3.*no cached value"):
                xlsx_to_jsonl(source, output, sheet="Sheet1", cell_range="A1:A3")
            self.assertEqual(output.read_bytes(), b"previous")
            with self.assertRaisesRegex(ValueError, "A3.*cannot be recalculated"):
                xlsx_to_jsonl(source, output, sheet="Sheet1", cell_range="A1:A3", recalculate=True)
            self.assertEqual(output.read_bytes(), b"previous")

    def test_export_spans_read_batches(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "input.xlsx"
            output = Path(directory) / "output.jsonl"
            with elixcee.create_stream_bounded(str(source)) as writer:
                writer.append(["value"])
                for number in range(1025):
                    writer.append([number])
            xlsx_to_jsonl(source, output, sheet="Sheet1", cell_range="A1:A1026")
            values = [json.loads(line)["value"] for line in output.read_text().splitlines()]
            self.assertEqual(values, list(range(1025)))

    def test_dates_round_trip(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "input.jsonl"
            workbook = Path(directory) / "book.xlsx"
            output = Path(directory) / "output.jsonl"
            source.write_text('{"day":"2024-02-29"}\n{"day":null}\n', encoding="utf-8")
            jsonl_to_xlsx(source, workbook, columns=["day"], date_columns=["day"])
            xlsx_to_jsonl(workbook, output, sheet="Sheet1", cell_range="A1:A3", date_columns=["day"])
            self.assertEqual([json.loads(line) for line in output.read_text().splitlines()],
                             [{"day": "2024-02-29"}, {"day": None}])

    def test_unmodeled_error_is_not_exported_as_text(self):
        with tempfile.TemporaryDirectory() as directory:
            original = Path(directory) / "original.xlsx"
            source = Path(directory) / "input.xlsx"
            dest = Path(directory) / "output.jsonl"
            with elixcee.create_stream_bounded(str(original)) as writer:
                writer.append(["value"])
                writer.append(["#SPILL!"])
            with zipfile.ZipFile(original) as input_zip, zipfile.ZipFile(source, "w") as output_zip:
                for entry in input_zip.infolist():
                    data = input_zip.read(entry.filename)
                    if entry.filename == "xl/worksheets/sheet1.xml":
                        data = data.replace(b'<c r="A2" t="inlineStr"><is><t xml:space="preserve">#SPILL!</t></is></c>',
                                            b'<c r="A2" t="e"><v>#SPILL!</v></c>')
                        self.assertIn(b'<c r="A2" t="e">', data)
                    output_zip.writestr(entry, data)
            dest.write_bytes(b"previous")
            with self.assertRaisesRegex(ValueError, "Excel error"):
                xlsx_to_jsonl(source, dest, sheet="Sheet1", cell_range="A1:A2")
            self.assertEqual(dest.read_bytes(), b"previous")

    def test_export_rectangle_and_empty_rows(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "data.xlsx"
            output = Path(directory) / "data.jsonl"
            with elixcee.create_stream_bounded(str(source), sheet_name="Data") as writer:
                writer.append([None, "商品", "数量"])
                writer.append([None, "007", 2])
                writer.append([None, None, None])
                writer.append([None, "日本語\n品", None])
            xlsx_to_jsonl(source, output, sheet="Data", cell_range="B1:C4")
            records = [json.loads(line) for line in output.read_text(encoding="utf-8").splitlines()]
            self.assertEqual(records, [{"商品": "007", "数量": 2},
                                       {"商品": None, "数量": None},
                                       {"商品": "日本語\n品", "数量": None}])

    def test_export_error_preserves_destination(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "data.xlsx"
            output = Path(directory) / "data.jsonl"
            with elixcee.create_stream_bounded(str(source)) as writer:
                writer.append(["value"])
                writer.append([elixcee.ExcelError("#DIV/0!")])
            output.write_bytes(b"previous")
            with self.assertRaisesRegex(ValueError, "Excel error"):
                xlsx_to_jsonl(source, output, sheet="Sheet1", cell_range="A1:A2")
            self.assertEqual(output.read_bytes(), b"previous")

    def test_order_missing_keys_and_literal_formula(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "data.jsonl"
            output = Path(directory) / "data.xlsx"
            source.write_text('{"数量":2,"商品":"=1+1"}\n{"商品":"日本語\\n品"}\n', encoding="utf-8")
            jsonl_to_xlsx(source, output, columns=["商品", "数量"])
            self.assertEqual(list(elixcee.open_stream(str(output))), [
                ["商品", "数量"], ["=1+1", 2], ["日本語\n品"]
            ])
            self.assertIsNone(elixcee.load_workbook(str(output)).get_cell(3, 2))

    def test_bad_records_keep_existing_output(self):
        cases = ['{"x":1,"x":2}', '{"x":NaN}', '{"other":1}',
                 '{"x":[]}', '', '{"x":9007199254740993}']
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "data.jsonl"
            output = Path(directory) / "data.xlsx"
            for case in cases:
                with self.subTest(case=case):
                    source.write_text('{"x":1}\n' + case + '\n', encoding="utf-8")
                    output.write_bytes(b"existing output")
                    with self.assertRaisesRegex(ValueError, "line 2"):
                        jsonl_to_xlsx(source, output, columns=["x"])
                    self.assertEqual(output.read_bytes(), b"existing output")


if __name__ == "__main__":
    unittest.main()
