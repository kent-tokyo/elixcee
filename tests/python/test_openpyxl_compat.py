"""elixcee.openpyxl: openpyxl-style object API over Vm."""

from __future__ import annotations

import datetime as dt
import os
import tempfile
import zipfile

import elixcee.openpyxl as openpyxl
from elixcee.openpyxl import get_column_letter, column_index_from_string


def main() -> None:
    assert get_column_letter(28) == "AB" and column_index_from_string("ab") == 28

    wb = openpyxl.Workbook()
    assert wb.sheetnames == ["Sheet"]
    ws = wb.active
    ws.title = "Report"
    ws["A1"] = "Name"
    ws["B1"] = "Score"
    ws.append(["alice", 10, "=B2*2"])
    ws.append(["bob", 7, "=B3*2"])
    ws.cell(row=4, column=1, value="when")
    ws["B4"] = dt.date(2024, 3, 15)
    ws.freeze_panes = "A2"
    ws.column_dimensions["A"].width = 18
    ws.row_dimensions[1].height = 24
    ws["A2"].hyperlink = "https://example.com/alice"
    ws.merge_cells("A6:B6")
    data = wb.create_sheet("Data")
    data["A1"] = 1
    assert wb.sheetnames == ["Report", "Data"]
    assert wb.active.title == "Report"

    assert ws["C2"].value == "=B2*2"
    assert ws.max_row == 4 and ws.max_column == 3, (ws.max_row, ws.max_column)
    assert ws["B4"].value == dt.datetime(2024, 3, 15)
    assert ws["B4"].is_date
    assert "A6" in ws.merged_cells
    rows = list(ws.iter_rows(min_row=2, max_row=3, values_only=True))
    assert rows == [("alice", 10, "=B2*2"), ("bob", 7, "=B3*2")], rows
    block = ws["A2:B3"]
    assert [[c.coordinate for c in r] for r in block] == [["A2", "B2"], ["A3", "B3"]]

    with tempfile.TemporaryDirectory() as tmp:
        path = os.path.join(tmp, "compat.xlsx")
        wb.save(path)
        with zipfile.ZipFile(path) as archive:
            workbook_xml = archive.read("xl/workbook.xml").decode()
        assert 'name="Report"' in workbook_xml and 'name="Data"' in workbook_xml, workbook_xml

        loaded = openpyxl.load_workbook(path)
        assert loaded.sheetnames == ["Report", "Data"]
        rws = loaded["Report"]
        assert rws["C2"].value == "=B2*2"
        assert rws.freeze_panes == "A2"
        assert rws.column_dimensions["A"].width == 18
        assert rws.row_dimensions[1].height == 24

        values = openpyxl.load_workbook(path, data_only=True)
        vws = values["Report"]
        assert vws["C2"].value == 20 and vws["C3"].value == 14, (vws["C2"].value, vws["C3"].value)
        vws["B2"] = 50
        values.calculate()
        assert vws["C2"].value == 100
        del values["Data"]
        assert values.sheetnames == ["Report"]
        out = os.path.join(tmp, "compat2.xlsx")
        values.save(out)
        assert openpyxl.load_workbook(out, data_only=True)["Report"]["C2"].value == 100

    try:
        wb["Missing"]
    except KeyError:
        pass
    else:
        raise AssertionError("expected KeyError")
    differential_against_openpyxl()
    print("elixcee.openpyxl ok")


def differential_against_openpyxl() -> None:
    """When real openpyxl is installed, both must read its file identically."""
    try:
        import openpyxl as real  # type: ignore[import-not-found]
    except ImportError:
        print("openpyxl not installed; skipping differential check")
        return
    with tempfile.TemporaryDirectory() as tmp:
        path = os.path.join(tmp, "real.xlsx")
        wb = real.Workbook()
        ws = wb.active
        ws.title = "Main"
        ws.append(["a", "b", "c"])
        ws.append([1, 2.5, "=A2+B2"])
        ws.append([dt.datetime(2024, 5, 1, 12, 30), True, None])
        ws["E5"] = "far"
        ws.freeze_panes = "B2"
        wb.create_sheet("Two")["A1"] = "x"
        wb.save(path)
        ours = openpyxl.load_workbook(path)
        theirs = real.load_workbook(path)
        assert ours.sheetnames == theirs.sheetnames
        for name in theirs.sheetnames:
            assert list(ours[name].values) == list(theirs[name].values), name
            assert ours[name].dimensions == theirs[name].dimensions, name
            assert ours[name].freeze_panes == theirs[name].freeze_panes, name


def check_append() -> None:
    """append mixes a one-call fast path with a per-cell path."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append([1, "a", True, None, 2.5])
    ws.append([None, None])  # nothing to write: the next row is unchanged
    ws.append(["=A1*2", dt.date(2024, 1, 2)])
    ws.cell(10, 1, "z")
    ws.append([3])
    assert [c.value for c in ws[1]] == [1, "a", True, None, 2.5]
    assert ws["A2"].value == "=A1*2"
    assert ws["B2"].value == dt.datetime(2024, 1, 2)
    assert ws["A11"].value == 3 and ws.max_row == 11


if __name__ == "__main__":
    main()
    check_append()

