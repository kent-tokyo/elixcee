"""Cell notes (openpyxl's ``cell.comment``) through the Python API.

When openpyxl is installed the files are also read back with it, and an
openpyxl-authored workbook with notes is edited in place.
"""

from __future__ import annotations

import os
import tempfile
import zipfile

import elixcee
import elixcee.openpyxl as compat

try:
    import openpyxl
    from openpyxl.comments import Comment as OpenpyxlComment
except ImportError:  # pragma: no cover - optional differential check
    openpyxl = None


def main() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        path = os.path.join(tmp, "notes.xlsx")
        vm = elixcee.Vm()
        vm.set_cell(1, 1, "Total")
        vm.set_comment("A1", "Sum of <all> & every row", author="kent")
        vm.set_comment("C3", "check", author="bob")
        vm.set_comment("C3", "check again")
        assert vm.get_comment("A1") == {"text": "Sum of <all> & every row", "author": "kent"}
        assert vm.get_comment("B2") is None
        assert [n["cell"] for n in vm.comments()] == ["A1", "C3"]
        vm.remove_comment("Z9")  # no note: no-op
        vm.save_workbook(path)

        with zipfile.ZipFile(path) as archive:
            names = archive.namelist()
            sheet = archive.read("xl/worksheets/sheet1.xml").decode()
        assert "xl/comments1.xml" in names and "xl/drawings/vmlDrawing1.vml" in names, names
        assert "<legacyDrawing" in sheet, sheet

        loaded = elixcee.load_workbook(path)
        assert loaded.comments() == [
            {"cell": "A1", "text": "Sum of <all> & every row", "author": "kent"},
            {"cell": "C3", "text": "check again", "author": ""},
        ]
        loaded.remove_comment("A1")
        loaded.set_comment("D4", "new")
        out = os.path.join(tmp, "notes2.xlsx")
        loaded.save_workbook(out)
        again = elixcee.load_workbook(out)
        assert [n["cell"] for n in again.comments()] == ["C3", "D4"], again.comments()

        # The openpyxl-style wrapper.
        wb = compat.Workbook()
        ws = wb.active
        ws["B2"] = 1
        ws["B2"].comment = compat.Comment("hello", "kent")
        assert ws["B2"].comment == compat.comments.Comment("hello", "kent")
        ws["B3"].comment = compat.Comment("bye", "kent")
        ws["B3"].comment = None
        assert ws["B3"].comment is None
        wrapped = os.path.join(tmp, "wrapped.xlsx")
        wb.save(wrapped)
        assert compat.load_workbook(wrapped).active["B2"].comment.text == "hello"

        if openpyxl is not None:
            ws = openpyxl.load_workbook(out).active
            # (openpyxl reads an empty author back as the string "None".)
            notes = {c.coordinate: c.comment.text
                     for row in ws.iter_rows() for c in row if c.comment}
            assert notes == {"C3": "check again", "D4": "new"}, notes

            # A workbook openpyxl wrote (absolute rels targets, ns0:/ns1: VML
            # prefixes): untouched notes survive a plain round trip and edits.
            src = os.path.join(tmp, "openpyxl_notes.xlsx")
            owb = openpyxl.Workbook()
            ows = owb.active
            ows["A1"] = "x"
            ows["A1"].comment = OpenpyxlComment("first", "alice")
            ows["D4"].comment = OpenpyxlComment("second", "alice")
            owb.save(src)
            edited = elixcee.load_workbook(src)
            assert len(edited.comments()) == 2
            plain = os.path.join(tmp, "plain.xlsx")
            edited.save_workbook(plain)
            with zipfile.ZipFile(plain) as archive:
                assert "<legacyDrawing" in archive.read("xl/worksheets/sheet1.xml").decode()
            edited.set_comment("A1", "first, edited", author="kent")
            edited.set_comment("E5", "third", author="bob")
            edited.remove_comment("D4")
            merged = os.path.join(tmp, "merged.xlsx")
            edited.save_workbook(merged)
            ws = openpyxl.load_workbook(merged).active
            notes = {c.coordinate: (c.comment.text, c.comment.author)
                     for row in ws.iter_rows() for c in row if c.comment}
            assert notes == {"A1": ("first, edited", "kent"), "E5": ("third", "bob")}, notes
    print("cell notes API ok")


if __name__ == "__main__":
    main()
