"""Document properties (docProps/core.xml): Vm methods, the elixcee.openpyxl
wrapper, and a loaded file's properties surviving edits. When openpyxl is
installed, saved files are read back with it."""

from __future__ import annotations

import datetime as dt
import os
import tempfile
import zipfile

import elixcee
import elixcee.openpyxl as compat

try:
    import openpyxl
except ImportError:  # pragma: no cover - openpyxl is optional
    openpyxl = None


def expect_error(exc, fn, *args, **kwargs) -> None:
    try:
        fn(*args, **kwargs)
    except exc:
        return
    raise AssertionError(f"{fn.__name__}{args}{kwargs} did not raise {exc.__name__}")


def vm_api(tmp: str) -> None:
    vm = elixcee.Vm()
    vm.set_range("A1", [[1]])
    assert vm.properties() == {}
    plain = os.path.join(tmp, "plain.xlsx")
    vm.save_workbook(plain)
    with zipfile.ZipFile(plain) as z:
        assert "docProps/core.xml" not in z.namelist()

    vm.set_properties(title="月次レポート <Q1>", creator="経理部", keywords="budget, 2024",
                      created=dt.datetime(2024, 3, 15, 9, 30), modified="2024-03-16T10:00:00Z")
    expect_error(ValueError, vm.set_properties, modified="yesterday")
    expect_error(TypeError, vm.set_properties, created=12)
    props = vm.properties()
    assert props["created"] == "2024-03-15T09:30:00Z", props
    assert props["title"] == "月次レポート <Q1>"
    path = os.path.join(tmp, "props.xlsx")
    vm.save_workbook(path)
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        types = z.read("[Content_Types].xml").decode()
        rels = z.read("_rels/.rels").decode()
    assert "docProps/core.xml" in names
    assert "/docProps/core.xml" in types and "core-properties" in rels

    if openpyxl is not None:
        wb = openpyxl.load_workbook(path)
        assert wb.properties.title == "月次レポート <Q1>" and wb.properties.creator == "経理部"
        assert wb.properties.created == dt.datetime(2024, 3, 15, 9, 30)

    # Loaded properties survive other edits and a partial update.
    loaded = elixcee.load_workbook(path)
    assert loaded.properties()["creator"] == "経理部"
    loaded.set_properties(subject="Sales", keywords="")
    out = os.path.join(tmp, "updated.xlsx")
    loaded.save_workbook(out)
    again = elixcee.load_workbook(out).properties()
    assert again["subject"] == "Sales" and again["creator"] == "経理部", again
    assert "keywords" not in again
    with zipfile.ZipFile(out) as z:
        assert z.read("[Content_Types].xml").decode().count("/docProps/core.xml") == 1
        assert z.read("_rels/.rels").decode().count("core-properties") == 1


def openpyxl_file(tmp: str) -> None:
    if openpyxl is None:
        return
    wb = openpyxl.Workbook()
    wb.properties.creator = "Alice"
    wb.properties.title = "Plan"
    src = os.path.join(tmp, "openpyxl.xlsx")
    wb.save(src)
    vm = elixcee.load_workbook(src)
    assert vm.properties()["creator"] == "Alice"
    vm.set_range("A1", [[1]])
    untouched = os.path.join(tmp, "untouched.xlsx")
    vm.save_workbook(untouched)
    assert openpyxl.load_workbook(untouched).properties.title == "Plan"
    vm.set_properties(last_modified_by="Bob")
    out = os.path.join(tmp, "openpyxl-out.xlsx")
    vm.save_workbook(out)
    back = openpyxl.load_workbook(out).properties
    assert back.creator == "Alice" and back.title == "Plan" and back.lastModifiedBy == "Bob"


def wrapper_api(tmp: str) -> None:
    wb = compat.Workbook()
    wb.properties.creator = "Carol"
    wb.properties.title = "Budget"
    wb.properties.created = dt.datetime(2025, 1, 2, 3, 4, 5)
    assert wb.properties.creator == "Carol"
    assert wb.properties.created == dt.datetime(2025, 1, 2, 3, 4, 5)
    assert wb.properties.subject is None
    wb.properties.title = None
    assert wb.properties.title is None
    try:
        wb.properties.author = "x"
    except AttributeError:
        pass
    else:
        raise AssertionError("unknown property should fail")
    path = os.path.join(tmp, "wrapper.xlsx")
    wb.save(path)
    if openpyxl is not None:
        real = openpyxl.load_workbook(path).properties
        assert real.creator == "Carol" and real.created == dt.datetime(2025, 1, 2, 3, 4, 5)


def main() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        vm_api(tmp)
        openpyxl_file(tmp)
        wrapper_api(tmp)
    print("document properties: ok")


if __name__ == "__main__":
    main()
