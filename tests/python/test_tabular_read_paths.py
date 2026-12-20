"""Compare workbook and streaming reads for tabular conversion inputs."""

import tempfile
import unittest
import zipfile
import json
from pathlib import Path

import elixcee
from elixcee.jsonl import xlsx_to_jsonl


class TabularReadPaths(unittest.TestCase):
    def test_empty_string_formula_cache_is_distinct_from_missing(self):
        with tempfile.TemporaryDirectory() as directory:
            base = Path(directory) / "base.xlsx"
            source = Path(directory) / "formula.xlsx"
            output = Path(directory) / "output.jsonl"
            with elixcee.create_stream_bounded(str(base)) as writer:
                writer.append(["result"])
                writer.append([1])
            with zipfile.ZipFile(base) as input_zip, zipfile.ZipFile(source, "w") as output_zip:
                for entry in input_zip.infolist():
                    data = input_zip.read(entry.filename)
                    if entry.filename == "xl/worksheets/sheet1.xml":
                        data = data.replace(b'<c r="A2"><v>1</v></c>',
                                            b'<c r="A2" t="str"><f>""</f><v/></c>')
                        self.assertIn(b'<v/>', data)
                    output_zip.writestr(entry, data)
            self.assertEqual(elixcee.load_workbook(str(source)).get_cell(2, 1), "")
            self.assertEqual(list(elixcee.open_stream(str(source)))[1], [""])
            xlsx_to_jsonl(source, output, sheet="Sheet1", cell_range="A1:A2")
            self.assertEqual(json.loads(output.read_text()), {"result": ""})

    def test_positions_and_scalar_values(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "input.xlsx"
            with elixcee.create_stream_bounded(str(path)) as writer:
                writer.append(["code", "quantity", "enabled"])
                writer.append(["007", 7, True])
                writer.append([None, None, None])
                writer.append(["日本語", 0, False])

            workbook = elixcee.load_workbook(str(path))
            reader = elixcee.open_stream(str(path), include_row_numbers=True)
            streamed = dict(reader)
            self.assertEqual(reader.termination_reason, "eof")
            for row_number in (1, 2, 4):
                for column in range(1, 4):
                    expected = workbook.get_cell(row_number, column)
                    actual = streamed[row_number][column - 1]
                    self.assertEqual(actual, expected)
                    self.assertIs(type(actual), type(expected))
            self.assertEqual(streamed[2][0], "007")
            self.assertEqual(streamed[4][0], "日本語")

    def test_formula_cache_and_error_values(self):
        with tempfile.TemporaryDirectory() as directory:
            base = Path(directory) / "base.xlsx"
            path = Path(directory) / "formulas.xlsx"
            with elixcee.create_stream_bounded(str(base)) as writer:
                writer.append(["cached", "missing", "error"])
                writer.append([1, 2, 3])
            with zipfile.ZipFile(base) as source, zipfile.ZipFile(path, "w") as target:
                for item in source.infolist():
                    data = source.read(item.filename)
                    if item.filename == "xl/worksheets/sheet1.xml":
                        data = data.replace(b'<c r="A2"><v>1</v></c>',
                                            b'<c r="A2"><f>1+1</f><v>9</v></c>')
                        data = data.replace(b'<c r="B2"><v>2</v></c>',
                                            b'<c r="B2"><f>1+1</f></c>')
                        data = data.replace(b'<c r="C2"><v>3</v></c>',
                                            b'<c r="C2" t="e"><v>#DIV/0!</v></c>')
                        self.assertIn(b'<f>1+1</f><v>9</v>', data)
                        self.assertIn(b'<f>1+1</f></c>', data)
                    target.writestr(item, data)
            workbook = elixcee.load_workbook(str(path))
            formulas = workbook.get_range_formulas("A2:C2")
            normal = workbook.get_range("A2:C2")[0]
            reader = elixcee.open_stream(str(path), include_row_numbers=True)
            streamed = dict(reader)[2]
            metadata_reader = elixcee.open_stream(str(path), include_row_numbers=True)
            self.assertFalse(metadata_reader._date1904)
            metadata_reader._enable_formula_metadata()
            next(metadata_reader)
            next(metadata_reader)
            self.assertEqual(metadata_reader._row_metadata, [
                (False, False, True, True), (False, False, True, False), (False, True, False, False)
            ])
            metadata_reader.close()
            self.assertEqual(formulas, [["1+1", "1+1", None]])
            self.assertEqual(normal, streamed)
            self.assertEqual(normal[0], 9)
            self.assertIsNone(normal[1])
            self.assertEqual(normal[2], elixcee.ExcelError("#DIV/0!"))
            output = Path(directory) / "output.jsonl"
            xlsx_to_jsonl(path, output, sheet="Sheet1", cell_range="A1:A2")
            self.assertEqual(json.loads(output.read_text()), {"cached": 9})
            xlsx_to_jsonl(path, output, sheet="Sheet1", cell_range="A1:A2", recalculate=True)
            self.assertEqual(json.loads(output.read_text()), {"cached": 2})
            workbook.recalculate()
            self.assertEqual(workbook.get_range("A2:B2"), [[2, 2]])


if __name__ == "__main__":
    unittest.main()
