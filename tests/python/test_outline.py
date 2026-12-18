"""Row/column grouping (outline levels): Vm methods, the elixcee.openpyxl
wrapper, a loaded file's groups surviving a save and a row insert. When
openpyxl is installed, saved files are read back with it."""

from __future__ import annotations

import os
import tempfile
import zipfile

import elixcee
import elixcee.openpyxl as compat

try:
    import openpyxl
except ImportError:  # pragma: no cover - openpyxl is optional
    openpyxl = None


def expect_value_error(fn, *args, **kwargs) -> None:
    try:
        fn(*args, **kwargs)
    except ValueError:
        return
    raise AssertionError(f"{fn.__name__}{args}{kwargs} did not raise ValueError")


def sheet_xml(path: str) -> str:
    with zipfile.ZipFile(path) as z:
        return z.read("xl/worksheets/sheet1.xml").decode()


def vm_api(tmp: str) -> None:
    vm = elixcee.Vm()
    vm.set_range("A1:A6", [[1], [2], [3], [4], [5], ["total"]])
    vm.group_rows(2, 5, hidden=True)
    vm.group_rows(3, 4, outline_level=2)
    vm.group_columns("B", "D")
    vm.group_columns("F:G", outline_level=2)
    assert vm.row_outline_level(3) == 2 and vm.row_outline_level(5) == 1
    assert vm.row_outline_level(6) == 0 and vm.column_outline_level("C") == 1
    assert vm.column_outline_level(7) == 2
    assert vm.hidden_rows() == [2, 3, 4, 5]
    expect_value_error(vm.group_rows, 2, 3, outline_level=8)
    expect_value_error(vm.group_rows, 5, 2)
    expect_value_error(vm.group_columns, "B", sheet="Nope")

    path = os.path.join(tmp, "vm.xlsx")
    vm.save_workbook(path)
    xml = sheet_xml(path)
    assert 'outlineLevelRow="2"' in xml and 'outlineLevelCol="2"' in xml, xml[:400]
    assert '<row r="6" collapsed="1">' in xml, xml
    if openpyxl is not None:
        wb = openpyxl.load_workbook(path)
        ws = wb.active
        assert ws.row_dimensions[2].outline_level == 1 and ws.row_dimensions[2].hidden
        assert ws.row_dimensions[4].outline_level == 2
        assert ws.row_dimensions[6].collapsed
        assert ws.column_dimensions["C"].outline_level == 1
        assert ws.column_dimensions["G"].outline_level == 2
        assert ws.sheet_format.outlineLevelRow == 2

    # Loaded groups survive a save untouched, follow a row insert, and can
    # be removed.
    loaded = elixcee.load_workbook(path)
    assert loaded.row_outline_level(4) == 2
    kept = os.path.join(tmp, "kept.xlsx")
    loaded.save_workbook(kept)
    assert '<row r="4" hidden="1" outlineLevel="2">' in sheet_xml(kept)
    loaded.insert_rows(1)
    assert loaded.row_outline_level(5) == 2 and loaded.row_outline_level(2) == 0
    loaded.ungroup_rows(3, 6)
    loaded.ungroup_columns("A", "H")
    plain = os.path.join(tmp, "plain.xlsx")
    loaded.save_workbook(plain)
    xml = sheet_xml(plain)
    assert "outlineLevel" not in xml and 'hidden="1"' not in xml, xml


def openpyxl_file_survives(tmp: str) -> None:
    if openpyxl is None:
        return
    wb = openpyxl.Workbook()
    ws = wb.active
    for r in range(1, 11):
        ws.cell(r, 1, r)
    ws.row_dimensions.group(2, 4, hidden=True)
    ws.column_dimensions.group("B", "C", outline_level=1)
    src = os.path.join(tmp, "openpyxl.xlsx")
    wb.save(src)
    vm = elixcee.load_workbook(src)
    vm.set_range("B1", [[99]])
    out = os.path.join(tmp, "openpyxl-out.xlsx")
    vm.save_workbook(out)
    back = openpyxl.load_workbook(out).active
    assert back.row_dimensions[3].outline_level == 1 and back.row_dimensions[3].hidden
    assert back.column_dimensions["B"].outline_level == 1


def wrapper_api(tmp: str) -> None:
    wb = compat.Workbook()
    ws = wb.active
    for r in range(1, 8):
        ws.cell(r, 1, r)
    ws.row_dimensions.group(2, 5, outline_level=1, hidden=True)
    ws.column_dimensions.group("B", "D", hidden=False)
    ws.row_dimensions[7].outline_level = 3
    assert ws.row_dimensions[3].outline_level == 1 and ws.row_dimensions[3].hidden
    assert ws.column_dimensions["C"].outline_level == 1
    assert ws.row_dimensions[7].outline_level == 3
    path = os.path.join(tmp, "wrapper.xlsx")
    wb.save(path)
    if openpyxl is not None:
        rws = openpyxl.load_workbook(path).active
        assert rws.row_dimensions[4].outline_level == 1 and rws.row_dimensions[4].hidden
        assert rws.column_dimensions["D"].outline_level == 1
        assert rws.row_dimensions[7].outline_level == 3


def main() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        vm_api(tmp)
        openpyxl_file_survives(tmp)
        wrapper_api(tmp)
    print("outline: ok")


if __name__ == "__main__":
    main()
