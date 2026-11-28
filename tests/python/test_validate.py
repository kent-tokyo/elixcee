"""``elixcee.validate``: structural checks for Excel repair prompts.

Files elixcee writes with notes, pictures, conditional formats, tables, merges
and hyperlinks must come out clean, and deliberately broken packages must be
caught.
"""

from __future__ import annotations

import os
import struct
import tempfile
import zipfile
import zlib

import elixcee


def png(width: int, height: int) -> bytes:
    raw = b"".join(b"\x00" + b"\x00\x00\xff" * width for _ in range(height))

    def chunk(tag: bytes, data: bytes) -> bytes:
        body = tag + data
        return struct.pack(">I", len(data)) + body + struct.pack(">I", zlib.crc32(body))

    header = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    return b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", header) + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b"")


def errors(path: str) -> list[dict]:
    return [f for f in elixcee.validate(path) if f["severity"] == "error"]


def rewrite(src: str, dst: str, edit) -> None:
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = edit(item.filename, zin.read(item.filename))
            if data is not None:
                zout.writestr(item, data)


def main() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        path = os.path.join(tmp, "rich.xlsx")
        vm = elixcee.Vm()
        vm.set_range("A1:C4", [["name", "qty", "price"], ["a", 1, 2.5], ["b", 2, 3.5], ["c", 3, 4.5]])
        vm.set_comment("A1", "header", author="kent")
        vm.add_image(png(8, 8), "E2")
        vm.add_conditional_format("B2:B4", "cellIs", operator=">", formula="1", fill_color="FFC7CE")
        vm.merge_cells("E10:F11")
        vm.set_hyperlink("A6", "https://example.com")
        vm.set_sheet("Second")
        vm.set_cell(1, 1, "x")
        vm.save_workbook(path)
        assert elixcee.validate(path) == [], elixcee.validate(path)

        # A duplicate sheet name, a dangling relationship and a missing content type.
        broken = os.path.join(tmp, "broken.xlsx")

        def damage(name: str, data: bytes):
            if name == "xl/workbook.xml":
                return data.replace(b'name="Second"', b'name="SHEET1"')
            if name == "xl/worksheets/_rels/sheet1.xml.rels":
                return data.replace(b"../drawings/drawing1.xml", b"../drawings/missing.xml")
            if name == "[Content_Types].xml":
                return data.replace(b'<Default Extension="png" ContentType="image/png"/>', b"")
            return data

        rewrite(path, broken, damage)
        codes = {f["code"] for f in errors(broken)}
        for expected in ("sheet-name-duplicate", "relationship-target-missing"):
            assert expected in codes, (expected, elixcee.validate(broken))

        # Malformed XML.
        malformed = os.path.join(tmp, "malformed.xlsx")
        rewrite(path, malformed, lambda n, d: d.replace(b"</sheetData>", b"") if n == "xl/worksheets/sheet1.xml" else d)
        assert any(f["code"] == "xml-malformed" for f in errors(malformed)), elixcee.validate(malformed)

        for bad, error in ((os.path.join(tmp, "nope.xlsx"), OSError),):
            try:
                elixcee.validate(bad)
            except error:
                pass
            else:
                raise AssertionError(f"expected {error.__name__}")
        text = os.path.join(tmp, "text.xlsx")
        with open(text, "w") as handle:
            handle.write("not a zip")
        try:
            elixcee.validate(text)
        except ValueError:
            pass
        else:
            raise AssertionError("expected ValueError for a non-ZIP file")
    print("validate ok")


if __name__ == "__main__":
    main()
