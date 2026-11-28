"""Freeze panes, row heights, column widths and hyperlinks through the Python API."""

from __future__ import annotations

import os
import tempfile
import zipfile

import elixcee


def main() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        path = os.path.join(tmp, "layout.xlsx")
        vm = elixcee.Vm()
        vm.set_cell(1, 1, "Name")
        vm.set_cell(1, 2, "Score")
        vm.set_freeze_panes("B2")
        vm.set_row_height(1, 28)
        vm.set_column_width("A", 24)
        vm.set_column_width("B:C", 10.5)
        vm.set_column_width(4, 6)
        assert vm.freeze_panes() == "B2"
        assert vm.column_width(3) == 10.5
        vm.save_workbook(path)

        with zipfile.ZipFile(path) as archive:
            xml = archive.read("xl/worksheets/sheet1.xml").decode()
        assert 'state="frozen"' in xml and 'topLeftCell="B2"' in xml, xml

        loaded = elixcee.load_workbook(path)
        assert loaded.freeze_panes() == "B2"
        assert loaded.row_height(1) == 28
        assert loaded.column_width(1) == 24
        assert loaded.column_width(2) == 10.5
        assert loaded.column_width(3) == 10.5
        assert loaded.column_width(4) == 6
        assert loaded.column_width(5) is None

        loaded.set_freeze_panes(None)
        loaded.set_column_width("B", None)
        out = os.path.join(tmp, "layout2.xlsx")
        loaded.save_workbook(out)
        again = elixcee.load_workbook(out)
        assert again.freeze_panes() is None
        assert again.column_width(2) is None
        assert again.column_width(3) == 10.5

        for bad in (lambda: vm.set_freeze_panes("A1:B2"), lambda: vm.set_column_width("D:B", 5),
                    lambda: vm.set_column_width(0, 5), lambda: vm.set_row_height(1, 500)):
            try:
                bad()
            except ValueError:
                pass
            else:
                raise AssertionError("expected ValueError")
        link_path = os.path.join(tmp, "links.xlsx")
        links = elixcee.Vm()
        links.set_cell(1, 1, "site")
        links.set_cell(2, 1, "jump")
        links.set_hyperlink("A1", url="https://example.com/", tooltip="Open")
        links.set_hyperlink("A2", location="Sheet1!C5")
        links.save_workbook(link_path)
        with zipfile.ZipFile(link_path) as archive:
            sheet = archive.read("xl/worksheets/sheet1.xml").decode()
            rels = archive.read("xl/worksheets/_rels/sheet1.xml.rels").decode()
        assert 'location="Sheet1!C5"' in sheet, sheet
        assert 'TargetMode="External"' in rels and "https://example.com/" in rels, rels
        relinked = elixcee.load_workbook(link_path)
        relinked.remove_hyperlink("A1")
        out = os.path.join(tmp, "links2.xlsx")
        relinked.save_workbook(out)
        with zipfile.ZipFile(out) as archive:
            sheet = archive.read("xl/worksheets/sheet1.xml").decode()
        assert 'ref="A1"' not in sheet and 'ref="A2"' in sheet, sheet
        for bad in (lambda: links.set_hyperlink("A1"),
                    lambda: links.set_hyperlink("A1", url="x", location="y"),
                    lambda: links.set_hyperlink("A1:B2", url="x")):
            try:
                bad()
            except ValueError:
                pass
            else:
                raise AssertionError("expected ValueError")
    print("sheet layout and hyperlink API ok")


if __name__ == "__main__":
    main()
