"""Sheet view options (zoom, gridlines, headings, zeros, right-to-left) and
manual page breaks: Vm methods, the elixcee.openpyxl wrapper, and a loaded
file's settings surviving a save. When openpyxl is installed, saved files
are read back with it."""

from __future__ import annotations

import os
import tempfile

import elixcee
import elixcee.openpyxl as compat

try:
    import openpyxl
    from openpyxl.worksheet.pagebreak import Break as RealBreak
except ImportError:  # pragma: no cover - openpyxl is optional
    openpyxl = None


def expect_value_error(fn, *args, **kwargs) -> None:
    try:
        fn(*args, **kwargs)
    except ValueError:
        return
    raise AssertionError(f"{fn.__name__}{args}{kwargs} did not raise ValueError")


def vm_api(tmp: str) -> None:
    vm = elixcee.Vm()
    vm.set_range("A1:A30", [[i] for i in range(30)])
    assert vm.sheet_view() == {"zoom": 100, "show_grid_lines": True, "show_headers": True,
                               "show_zeros": True, "right_to_left": False}
    vm.set_sheet_view(zoom=85, show_grid_lines=False, right_to_left=True)
    vm.set_freeze_panes("A2")
    vm.add_page_break(row=10)
    vm.add_page_break(row=20, col="C")
    vm.remove_page_break(row=20)
    expect_value_error(vm.set_sheet_view, zoom=5)
    expect_value_error(vm.add_page_break)
    expect_value_error(vm.add_page_break, row=0)
    view = vm.sheet_view()
    assert view["zoom"] == 85 and not view["show_grid_lines"] and view["right_to_left"]
    assert vm.page_breaks() == {"rows": [10], "cols": [3]}
    vm.insert_rows(5, 2)
    assert vm.page_breaks()["rows"] == [12]

    path = os.path.join(tmp, "vm.xlsx")
    vm.save_workbook(path)
    if openpyxl is not None:
        ws = openpyxl.load_workbook(path).active
        assert ws.sheet_view.zoomScale == 85 and ws.sheet_view.showGridLines is False
        assert ws.sheet_view.rightToLeft and ws.freeze_panes == "A2"
        assert [b.id for b in ws.row_breaks.brk] == [12]
        assert [b.id for b in ws.col_breaks.brk] == [3]

    loaded = elixcee.load_workbook(path)
    assert loaded.sheet_view()["zoom"] == 85
    assert loaded.page_breaks() == {"rows": [12], "cols": [3]}
    loaded.set_range("B1", [[1]])
    kept = os.path.join(tmp, "kept.xlsx")
    loaded.save_workbook(kept)
    again = elixcee.load_workbook(kept)
    assert again.sheet_view()["show_grid_lines"] is False
    assert again.page_breaks() == {"rows": [12], "cols": [3]}


def openpyxl_file(tmp: str) -> None:
    if openpyxl is None:
        return
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = 1
    ws.sheet_view.zoomScale = 150
    ws.sheet_view.showGridLines = False
    ws.row_breaks.append(RealBreak(id=5))
    src = os.path.join(tmp, "openpyxl.xlsx")
    wb.save(src)
    vm = elixcee.load_workbook(src)
    assert vm.sheet_view()["zoom"] == 150 and vm.page_breaks()["rows"] == [5]
    vm.add_page_break(row=9)
    out = os.path.join(tmp, "openpyxl-out.xlsx")
    vm.save_workbook(out)
    back = openpyxl.load_workbook(out).active
    assert back.sheet_view.zoomScale == 150 and back.sheet_view.showGridLines is False
    assert [b.id for b in back.row_breaks.brk] == [5, 9]


def wrapper_api(tmp: str) -> None:
    wb = compat.Workbook()
    ws = wb.active
    ws["A1"] = 1
    ws.sheet_view.zoomScale = 75
    ws.sheet_view.showGridLines = False
    ws.row_breaks.append(compat.Break(id=10))
    ws.col_breaks.append(compat.worksheet.pagebreak.Break(id=2))
    assert ws.sheet_view.zoomScale == 75 and ws.sheet_view.showGridLines is False
    assert [b.id for b in ws.row_breaks] == [10] and len(ws.col_breaks) == 1
    path = os.path.join(tmp, "wrapper.xlsx")
    wb.save(path)
    if openpyxl is not None:
        rws = openpyxl.load_workbook(path).active
        assert rws.sheet_view.zoomScale == 75 and rws.sheet_view.showGridLines is False
        assert [b.id for b in rws.row_breaks.brk] == [10]
        assert [b.id for b in rws.col_breaks.brk] == [2]


def main() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        vm_api(tmp)
        openpyxl_file(tmp)
        wrapper_api(tmp)
    print("sheet view: ok")


if __name__ == "__main__":
    main()
