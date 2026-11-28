"""elixcee.read_values must return exactly what load_workbook + get_range does.

Run against an installed wheel with:
    python -I tests/python/test_read_values.py
"""

import pathlib
import tempfile
import unittest
import zipfile

import elixcee

ROOT = pathlib.Path(__file__).resolve().parents[2]
NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def column_letter(index):
    letters = ""
    while index:
        index, rem = divmod(index - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


def via_load_workbook(path, sheet=None):
    vm = elixcee.load_workbook(str(path), sheet=sheet)
    rows, cols = vm.max_row(sheet), vm.max_column(sheet)
    if rows is None:
        return []
    return vm.get_range(f"A1:{column_letter(cols)}{rows}", sheet)


def write_xlsx(path, sheets, shared=None):
    """Write a minimal workbook; `sheets` maps name -> raw <sheetData> body."""
    overrides = "".join(
        f'<Override PartName="/xl/worksheets/sheet{i}.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        for i in range(1, len(sheets) + 1)
    )
    parts = {
        "[Content_Types].xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            f"{overrides}</Types>"
        ),
        "_rels/.rels": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            "</Relationships>"
        ),
        "xl/workbook.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            f'<workbook xmlns="{NS}" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
            + "".join(
                f'<sheet name="{name}" sheetId="{i}" r:id="rId{i}"/>'
                for i, name in enumerate(sheets, start=1)
            )
            + "</sheets></workbook>"
        ),
        "xl/_rels/workbook.xml.rels": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + "".join(
                f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>'
                for i in range(1, len(sheets) + 1)
            )
            + "</Relationships>"
        ),
    }
    for i, body in enumerate(sheets.values(), start=1):
        parts[f"xl/worksheets/sheet{i}.xml"] = (
            f'<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="{NS}">'
            f"<sheetData>{body}</sheetData></worksheet>"
        )
    if shared is not None:
        items = "".join(f"<si><t>{s}</t></si>" for s in shared)
        parts["xl/sharedStrings.xml"] = (
            f'<?xml version="1.0" encoding="UTF-8"?><sst xmlns="{NS}">{items}</sst>'
        )
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for name, payload in parts.items():
            archive.writestr(name, payload.encode("utf-8"))


MIXED = (
    '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c>'
    '<c r="C1"><v>1.5</v></c><c r="D1" s="1"><v>42</v></c><c r="F1" t="b"><v>1</v></c></row>'
    '<row r="2"><c r="A2" t="inlineStr"><is><t xml:space="preserve"> a &lt; b </t></is></c>'
    '<c r="B2" t="str"><v>x&amp;y</v></c><c r="C2" t="e"><v>#DIV/0!</v></c>'
    '<c r="D2" t="e"><v>#SPILL!</v></c><c r="E2"><f>1+1</f><v>2</v></c><c r="F2"><f>A1</f></c></row>'
    '<row r="4"><c r="B4" t="inlineStr"><is><t>株式会社テスト</t></is></c><c r="C4"><v>-0.25</v></c>'
    '<c r="D4"><v>1E+21</v></c><c r="E4"><v>not a number</v></c></row>'
)


class ReadValuesMatchesLoadWorkbook(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory(prefix="elixcee-read-values-")
        self.addCleanup(directory.cleanup)
        self.dir = pathlib.Path(directory.name)

    def assert_same(self, path, sheet=None):
        expected = via_load_workbook(path, sheet)
        actual = elixcee.read_values(str(path), sheet)
        self.assertEqual(actual, expected, f"{path} [{sheet}]")
        for row_a, row_e in zip(actual, expected):
            for a, e in zip(row_a, row_e):
                self.assertIs(type(a), type(e), f"{path}: {a!r} vs {e!r}")

    def test_mixed_cell_types(self):
        path = self.dir / "mixed.xlsx"
        write_xlsx(path, {"Data": MIXED}, shared=["zero", "one &amp; two"])
        self.assert_same(path)
        values = elixcee.read_values(str(path))
        self.assertEqual(values[0][:3], ["zero", "one & two", 1.5])
        self.assertEqual(values[1][0], " a < b ")
        self.assertIsInstance(values[1][2], elixcee.ExcelError)
        self.assertEqual(values[2], [None] * 6)

    def test_shapes_handled_by_the_full_reader(self):
        bodies = {
            "rich": '<row r="1"><c r="A1" t="inlineStr"><is><r><t>a</t></r><r><t>b</t></r></is></c></row>',
            "cdata": '<row r="1"><c r="A1" t="str"><v><![CDATA[x<y]]></v></c><c r="B1"><v>2</v></c></row>',
            "comment": '<row r="1"><!-- c --><c r="A1"><v>1</v></c></row>',
            "unordered": '<row r="3"><c r="C3"><v>3</v></c></row><row r="1"><c r="A1"><v>1</v></c><c r="A1"><v>9</v></c></row>',
        }
        path = self.dir / "fallback.xlsx"
        write_xlsx(path, bodies)
        for sheet in bodies:
            self.assert_same(path, sheet)

    def test_sheet_selection_and_errors(self):
        path = self.dir / "sheets.xlsx"
        write_xlsx(path, {"First": '<row r="1"><c r="A1"><v>1</v></c></row>', "Second": '<row r="2"><c r="B2"><v>2</v></c></row>', "Empty": ""})
        self.assertEqual(elixcee.read_values(str(path)), [[1]])
        self.assertEqual(elixcee.read_values(str(path), "second"), [[None, None], [None, 2]])
        self.assertEqual(elixcee.read_values(str(path), "Empty"), [])
        with self.assertRaises(ValueError):
            elixcee.read_values(str(path), "Missing")
        with self.assertRaises(OSError):
            elixcee.read_values(str(self.dir / "missing.xlsx"))

    def test_invalid_shared_string_index_is_rejected_like_load_workbook(self):
        path = self.dir / "bad-shared.xlsx"
        write_xlsx(path, {"S": '<row r="1"><c r="A1" t="s"><v>5</v></c></row>'}, shared=["only"])
        with self.assertRaises(OSError):
            elixcee.load_workbook(str(path))
        with self.assertRaises(OSError):
            elixcee.read_values(str(path))

    def test_repository_workbooks(self):
        files = sorted(
            p
            for pattern in ("*.xlsx", "*.xlsm", "*.ods")
            for base in ("compat/corpus/workbooks", "tests/fixtures/e2e", "compat/oracle-excel-com/fixtures/pristine", "compat/vba-diagnostics/artifacts")
            for p in (ROOT / base).rglob(pattern)
        )
        self.assertTrue(files)
        for path in files:
            for sheet in elixcee.load_workbook(str(path)).sheet_names():
                self.assert_same(path, sheet)

    def test_garbage_collector_setting_is_restored(self):
        import gc

        path = self.dir / "gc.xlsx"
        write_xlsx(path, {"S": '<row r="1"><c r="A1"><v>1</v></c></row>'})
        self.assertTrue(gc.isenabled())
        elixcee.read_values(str(path))
        self.assertTrue(gc.isenabled())
        gc.disable()
        try:
            elixcee.read_values(str(path))
            self.assertFalse(gc.isenabled())
        finally:
            gc.enable()
        with self.assertRaises(ValueError):
            elixcee.read_values(str(path), "Missing")
        self.assertTrue(gc.isenabled())

    def test_large_get_range_matches_small_ranges(self):
        # A range of 4096+ positions takes get_range's bulk path; it must
        # match the per-cell path used for smaller ranges.
        path = self.dir / "grid.xlsx"
        body = "".join(
            f'<row r="{r}">'
            + "".join(
                f'<c r="{column_letter(c)}{r}"><v>{r * c}</v></c>' if (r + c) % 3 else
                f'<c r="{column_letter(c)}{r}" t="inlineStr"><is><t>t{r}-{c}</t></is></c>'
                for c in range(1, 21) if (r * c) % 7
            )
            + "</row>"
            for r in range(1, 301)
        )
        write_xlsx(path, {"Grid": body})
        vm = elixcee.load_workbook(str(path))
        big = vm.get_range("A1:V310")
        small = []
        for start in range(1, 311, 100):
            small.extend(vm.get_range(f"A{start}:V{min(start + 99, 310)}"))
        self.assertEqual(big, small)
        vm.set_cell(5, 5, "changed")
        self.assertEqual(vm.get_range("A1:V310")[4][4], "changed")

    def test_openpyxl_written_workbook(self):
        try:
            import openpyxl
        except ImportError:
            self.skipTest("openpyxl not installed")
        path = self.dir / "openpyxl.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        for r in range(1, 201):
            ws.append([r, r / 8, f"s{r % 7}", r % 2 == 0, None, f"=A{r}*2"])
        wb.save(path)
        self.assert_same(path)


if __name__ == "__main__":
    unittest.main()
