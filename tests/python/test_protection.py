"""Sheet and workbook protection: Vm methods, the elixcee.openpyxl wrapper,
and protection of a loaded file surviving a save. When openpyxl is
installed, saved files are read back with it."""

from __future__ import annotations

import os
import tempfile
import zipfile

import elixcee
import elixcee.openpyxl as compat

try:
    import openpyxl
    from openpyxl.workbook.protection import WorkbookProtection as RealWorkbookProtection
except ImportError:  # pragma: no cover - openpyxl is optional
    openpyxl = None


def expect_value_error(fn, *args, **kwargs) -> None:
    try:
        fn(*args, **kwargs)
    except ValueError:
        return
    raise AssertionError(f"{fn.__name__}{args}{kwargs} did not raise ValueError")


def part(path: str, name: str) -> str:
    with zipfile.ZipFile(path) as z:
        return z.read(name).decode()


def vm_api(tmp: str) -> None:
    vm = elixcee.Vm()
    vm.set_range("A1", [[1]])
    assert vm.sheet_protection() is None and vm.workbook_protection() is None
    vm.protect_sheet("abc", allow=["select_locked_cells", "select_unlocked_cells", "sort"])
    vm.protect_workbook("x")
    assert vm.sheet_protection() == {
        "password_hash": "CC1A",
        "allow": ["select_locked_cells", "sort", "select_unlocked_cells"],
    }, vm.sheet_protection()
    assert vm.workbook_protection() == {"password_hash": "CEBA", "structure": True, "windows": False}
    expect_value_error(vm.protect_sheet, allow=["fly"])
    expect_value_error(vm.protect_sheet, "a", password_hash="CC1A")
    expect_value_error(vm.protect_sheet, password_hash="nothex")
    expect_value_error(vm.protect_sheet, sheet="Nope")

    path = os.path.join(tmp, "vm.xlsx")
    vm.save_workbook(path)
    sheet_xml = part(path, "xl/worksheets/sheet1.xml")
    assert '<sheetProtection password="CC1A" sheet="1" objects="1" scenarios="1" sort="0"/>' in sheet_xml
    assert sheet_xml.index("</sheetData>") < sheet_xml.index("<sheetProtection")
    workbook_xml = part(path, "xl/workbook.xml")
    assert '<workbookProtection workbookPassword="CEBA" lockStructure="1"/>' in workbook_xml
    assert workbook_xml.index("<workbookProtection") < workbook_xml.index("<sheets>")

    if openpyxl is not None:
        wb = openpyxl.load_workbook(path)
        ws = wb.active
        assert ws.protection.sheet and ws.protection.password == "CC1A"
        assert ws.protection.objects and not ws.protection.sort
        assert wb.security.lockStructure and wb.security.workbookPassword == "CEBA"

    # A loaded file keeps its protection on save, and it can be removed.
    loaded = elixcee.load_workbook(path)
    assert loaded.sheet_protection()["password_hash"] == "CC1A"
    loaded.set_range("B1", [[2]])
    kept = os.path.join(tmp, "kept.xlsx")
    loaded.save_workbook(kept)
    assert 'password="CC1A"' in part(kept, "xl/worksheets/sheet1.xml")
    assert "<workbookProtection" in part(kept, "xl/workbook.xml")
    loaded.unprotect_sheet()
    loaded.unprotect_workbook()
    assert loaded.sheet_protection() is None and loaded.workbook_protection() is None
    removed = os.path.join(tmp, "removed.xlsx")
    loaded.save_workbook(removed)
    assert "sheetProtection" not in part(removed, "xl/worksheets/sheet1.xml")
    assert "workbookProtection" not in part(removed, "xl/workbook.xml")


def openpyxl_file_survives(tmp: str) -> None:
    if openpyxl is None:
        return
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = 1
    ws.protection.sheet = True
    ws.protection.password = "secret"
    ws.protection.formatColumns = False
    wb.security = RealWorkbookProtection(workbookPassword="pw", lockStructure=True)
    src = os.path.join(tmp, "openpyxl.xlsx")
    wb.save(src)
    vm = elixcee.load_workbook(src)
    vm.set_range("A2", [[2]])
    out = os.path.join(tmp, "openpyxl-out.xlsx")
    vm.save_workbook(out)
    back = openpyxl.load_workbook(out)
    assert back.active.protection.sheet and back.active.protection.password == ws.protection.password
    assert not back.active.protection.formatColumns
    assert back.security.lockStructure and back.security.workbookPassword == wb.security.workbookPassword


def wrapper_api(tmp: str) -> None:
    assert compat.hash_password("abc") == "CC1A"
    wb = compat.Workbook()
    ws = wb.active
    ws["A1"] = "locked"
    assert not ws.protection.sheet
    ws.protection.sheet = True
    ws.protection.password = "abc"
    ws.protection.sort = False
    assert ws.protection.sheet and ws.protection.password == "CC1A" and not ws.protection.sort
    other = wb.create_sheet("Other")
    other.protection = compat.SheetProtection(sheet=True, formatCells=False)
    wb.security = compat.workbook.protection.WorkbookProtection(workbookPassword="x", lockStructure=True)
    assert wb.security.lockStructure and wb.security.workbookPassword == "CEBA"
    path = os.path.join(tmp, "wrapper.xlsx")
    wb.save(path)
    if openpyxl is not None:
        real = openpyxl.load_workbook(path)
        rws = real["Sheet"]
        assert rws.protection.sheet and rws.protection.password == "CC1A"
        assert not rws.protection.sort and rws.protection.formatCells
        assert not rws.protection.objects  # openpyxl's default, kept by the wrapper
        assert real["Other"].protection.sheet and not real["Other"].protection.formatCells
        assert real.security.lockStructure and real.security.workbookPassword == "CEBA"
    ws.protection.disable()
    wb.security = None
    assert not ws.protection.sheet and wb.security is None


def main() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        vm_api(tmp)
        openpyxl_file_survives(tmp)
        wrapper_api(tmp)
    print("protection: ok")


if __name__ == "__main__":
    main()
