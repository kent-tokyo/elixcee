"""elixcee.openpyxl: utils, formula translation, move_range and small cell APIs."""

from __future__ import annotations

import datetime as dt
import tempfile

import elixcee.openpyxl as openpyxl
from elixcee.openpyxl.formula import Tokenizer
from elixcee.openpyxl.formula.translate import Translator
from elixcee.openpyxl.utils import cell as cells
from elixcee.openpyxl.utils.datetime import from_excel, to_excel
from elixcee.openpyxl.utils.exceptions import InvalidFileException
from elixcee.openpyxl.worksheet.cell_range import CellRange

FORMULAS = [
    "=SUM(A1:B2,$C$3)", '=A1&"x""y("&B2', "=-A1+2.5E+3*-(B1%)", '=IF(A1>=1,"a",{1,2;3,4})',
    "='My Sheet'!A1+Sheet2!$B2:C$3", "=#N/A", "=SUM((A1,B2) C3:D4)", "=A:A+1:1+$A:C",
    "=LOG10(A1)+_xlfn.XLOOKUP(A1,B:B,C:C)", "=Table1[[#This Row],[Col A]]*2", "=1E5", "text",
]


def check_utils() -> None:
    assert cells.range_boundaries("A1:C3") == (1, 1, 3, 3)
    assert cells.range_boundaries("B:D") == (2, None, 4, None)
    assert cells.quote_sheetname("a'b") == "'a''b'"
    assert cells.absolute_coordinate("A1:B2") == "$A$1:$B$2"
    assert cells.coordinate_from_string("B3") == ("B", 3)
    assert list(cells.rows_from_range("A1:B2")) == [("A1", "B1"), ("A2", "B2")]
    assert cells.get_column_interval("A", "C") == ["A", "B", "C"]
    assert from_excel(45000) == dt.datetime(2023, 3, 15)
    assert to_excel(dt.date(2023, 3, 15)) == 45000
    box = CellRange("A1:B2")
    box.expand(right=1)
    assert box.coord == "A1:C2" and "B2" in box


def check_translator() -> None:
    """Tokens and translation must match openpyxl's when it is installed."""
    assert Translator("=SUM(A1:$B$2)", origin="C1").translate_formula("D2") == "=SUM(B2:$B$2)"
    for text, moved in [
        ("=A1#", "=C5#"), ("=@A1", "=@C5"), ("=SUM(@A1:B2,$A$1#)", "=SUM(@C5:D6,$A$1#)"),
        ("='My Sheet'!A1#+@Sheet2!B2", "='My Sheet'!C5#+@Sheet2!D6"),
        ("=#REF!+Sheet1!#REF!", "=#REF!+Sheet1!#REF!"),
    ]:
        assert Translator(text, "C3").translate_formula("E7") == moved, text
    try:
        from openpyxl.formula import Tokenizer as Theirs
        from openpyxl.formula.translate import Translator as TheirTranslator
    except ImportError:
        return
    for text in FORMULAS:
        ours = [(t.value, t.type, t.subtype) for t in Tokenizer(text).items]
        theirs = [(t.value, t.type, t.subtype) for t in Theirs(text).items]
        assert ours == theirs, (text, ours, theirs)
        assert Translator(text, "C3").translate_formula("E7") == TheirTranslator(
            text, "C3").translate_formula("E7"), text


def check_sheet_apis() -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    for row in [["a", "b"], [1, 2], [3, "=A3*2"]]:
        ws.append(row)
    ws["A2"].font = openpyxl.styles.Font(bold=True)
    assert ws["A2"].has_style and not ws["B9"].has_style
    assert [ws[c].data_type for c in ("A1", "A2", "B3")] == ["s", "n", "f"]
    ws.move_range("A2:B3", rows=1, cols=1, translate=True)  # overlaps itself
    assert [c.value for c in ws[3]][1:] == [1, 2] and ws["C4"].value == "=B4*2"
    assert ws["B3"].font.bold and ws["A2"].value is None and not ws["A2"].has_style
    del ws["A1"]
    assert ws["A1"].value is None
    ws.auto_filter.ref = "A1:C4"
    ws.auto_filter.add_filter_column(1, ["1"])
    assert ws.auto_filter.ref == "A1:C4" and len(ws.auto_filter.filterColumn) == 1
    wb.defined_names["n"] = openpyxl.DefinedName("n", attr_text="'My Sheet'!$A$1:$B$2")
    assert list(wb.defined_names["n"].destinations) == [("My Sheet", "$A$1:$B$2")]


def check_load_error() -> None:
    with tempfile.TemporaryDirectory() as directory:
        path = f"{directory}/bad.xlsx"
        with open(path, "wb") as out:
            out.write(b"not a zip")
        try:
            openpyxl.load_workbook(path)
        except InvalidFileException:
            return
        raise AssertionError("a broken file must raise InvalidFileException")


def check_write_only() -> None:
    wb = openpyxl.Workbook(write_only=True)
    ws = wb.create_sheet("Data")
    bold = openpyxl.cell.WriteOnlyCell(ws, value=3)
    bold.font = openpyxl.styles.Font(bold=True)
    ws.append([1, bold])
    assert wb.sheetnames == ["Data"] and ws["B1"].value == 3 and ws["B1"].font.bold
    size = openpyxl.worksheet.dimensions.ColumnDimension(ws, index="A", width=33)
    ws.column_dimensions["A"] = size
    assert ws.column_dimensions["A"].width == 33


def check_file_features() -> None:
    with tempfile.TemporaryDirectory() as directory:
        wb = openpyxl.Workbook()
        wb.epoch = openpyxl.utils.datetime.CALENDAR_MAC_1904
        ws = wb.active
        ws["A1"] = dt.datetime(2020, 1, 1)
        ws["B1"] = "#N/A"
        ws.defined_names["local"] = openpyxl.workbook.defined_name.DefinedName(
            "local", attr_text="Sheet!$A$1"
        )
        path = directory + "/t.xltx"
        wb.save(path)
        loaded = openpyxl.load_workbook(path)
        assert loaded.template
        assert loaded.active["A1"].value == dt.datetime(2020, 1, 1)
        assert loaded.active["B1"].data_type == "e"
        assert "local" in loaded.active.defined_names
    wb = openpyxl.Workbook()
    wb.active["A1"] = dt.datetime(2020, 1, 1)
    try:
        wb.epoch = openpyxl.utils.datetime.CALENDAR_MAC_1904
    except ValueError:
        pass
    else:
        raise AssertionError("changing the epoch would shift stored dates")


if __name__ == "__main__":
    check_utils()
    check_translator()
    check_sheet_apis()
    check_load_error()
    check_write_only()
    check_file_features()
    print("ok")
