"""Picture insertion (openpyxl's ``ws.add_image``) through the Python API.

When openpyxl is installed the files are also read back with it, and a
workbook openpyxl wrote with a picture of its own gets a second one added.
"""

from __future__ import annotations

import os
import struct
import tempfile
import zipfile
import zlib

import elixcee
import elixcee.openpyxl as compat

try:
    import openpyxl
    import PIL  # noqa: F401  (openpyxl drops pictures it cannot open without Pillow)
    from openpyxl.drawing.image import Image as OpenpyxlImage
except ImportError:  # pragma: no cover - optional differential check
    openpyxl = None


def png(width: int, height: int) -> bytes:
    raw = b"".join(b"\x00" + b"\xff\x00\x00" * width for _ in range(height))

    def chunk(tag: bytes, data: bytes) -> bytes:
        body = tag + data
        return struct.pack(">I", len(data)) + body + struct.pack(">I", zlib.crc32(body))

    header = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    return (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", header)
        + chunk(b"IDAT", zlib.compress(raw))
        + chunk(b"IEND", b"")
    )


def gif(width: int, height: int) -> bytes:
    # Every pixel is colour 0, each code preceded by a clear code so the LZW
    # code size stays at 3 bits.
    codes = [4, 0] * (width * height) + [5]
    bits = sum(code << (3 * i) for i, code in enumerate(codes))
    data = bits.to_bytes((3 * len(codes) + 7) // 8, "little")
    blocks = b"".join(
        bytes([len(data[i : i + 255])]) + data[i : i + 255] for i in range(0, len(data), 255)
    )
    return (
        b"GIF89a"
        + struct.pack("<HHBBB", width, height, 0x80, 0, 0)
        + b"\xff\x00\x00\x00\x00\xff"
        + b"\x2c"
        + struct.pack("<HHHHB", 0, 0, width, height, 0)
        + b"\x02"
        + blocks
        + b"\x00;"
    )


def main() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        image_path = os.path.join(tmp, "logo.png")
        with open(image_path, "wb") as handle:
            handle.write(png(40, 20))

        path = os.path.join(tmp, "pictures.xlsx")
        vm = elixcee.Vm()
        vm.set_cell(1, 1, "Logo")
        vm.add_image(image_path, "B2", description="Company <logo>")
        vm.add_image(png(10, 10), "D5", width=30)  # bytes; height follows: 30
        vm.add_image(gif(8, 4), "F1", height=8)  # width follows: 16
        vm.save_workbook(path)

        with zipfile.ZipFile(path) as archive:
            names = archive.namelist()
            sheet = archive.read("xl/worksheets/sheet1.xml").decode()
            drawing = archive.read("xl/drawings/drawing1.xml").decode()
            types = archive.read("[Content_Types].xml").decode()
        assert "xl/media/image1.png" in names and "xl/media/image3.gif" in names, names
        assert "<drawing " in sheet, sheet
        assert drawing.count("<xdr:oneCellAnchor") == 3, drawing
        assert 'cx="381000" cy="190500"' in drawing, drawing  # 40x20 px
        assert 'cx="285750" cy="285750"' in drawing, drawing  # 30x30 px
        assert 'cx="152400" cy="76200"' in drawing, drawing  # 16x8 px
        assert 'descr="Company &lt;logo&gt;"' in drawing, drawing
        assert "<xdr:col>1</xdr:col>" in drawing and "<xdr:row>4</xdr:row>" in drawing
        assert "image/gif" in types and "drawing+xml" in types, types

        # Bad input.
        for bad, error in ((b"not an image", ValueError), (os.path.join(tmp, "nope.png"), OSError)):
            try:
                vm.add_image(bad)
            except error:
                pass
            else:
                raise AssertionError(f"expected {error.__name__} for {bad!r}")

        # Adding to a loaded file keeps the first pictures and appends.
        loaded = elixcee.load_workbook(path)
        loaded.add_image(png(5, 5), "H8")
        out = os.path.join(tmp, "pictures2.xlsx")
        loaded.save_workbook(out)
        with zipfile.ZipFile(out) as archive:
            drawing = archive.read("xl/drawings/drawing1.xml").decode()
            names = archive.namelist()
        assert drawing.count("<xdr:oneCellAnchor") == 4, drawing
        assert len([n for n in names if n.startswith("xl/media/")]) == 4, names
        assert len([n for n in names if n.startswith("xl/drawings/drawing")]) == 1, names

        # The openpyxl-style wrapper.
        wb = compat.Workbook()
        ws = wb.active
        picture = compat.drawing.image.Image(image_path)
        picture.width = 80
        ws.add_image(picture, "C4")
        with open(image_path, "rb") as handle:
            ws.add_image(compat.Image(handle))
        wrapped = os.path.join(tmp, "wrapper.xlsx")
        wb.save(wrapped)
        with zipfile.ZipFile(wrapped) as archive:
            drawing = archive.read("xl/drawings/drawing1.xml").decode()
        assert 'cx="762000" cy="381000"' in drawing, drawing  # 80x40 px
        assert drawing.count("<xdr:oneCellAnchor") == 2, drawing

        if openpyxl is not None:
            ws = openpyxl.load_workbook(out).active
            assert len(ws._images) == 4, ws._images
            anchors = sorted(
                (img.anchor._from.row, img.anchor._from.col) for img in ws._images
            )
            assert anchors == [(0, 5), (1, 1), (4, 3), (7, 7)], anchors

            # A workbook openpyxl wrote with its own picture.
            wb = openpyxl.Workbook()
            wb.active["A1"] = "x"
            wb.active.add_image(OpenpyxlImage(image_path), "C3")
            wb.create_sheet("Other")
            source = os.path.join(tmp, "openpyxl.xlsx")
            wb.save(source)
            book = elixcee.load_workbook(source)
            book.add_image(png(12, 6), "A10")
            book.add_image(png(12, 6), "B2", sheet="Other")
            result = os.path.join(tmp, "openpyxl2.xlsx")
            book.save_workbook(result)
            reread = openpyxl.load_workbook(result)
            assert len(reread["Sheet"]._images) == 2, reread["Sheet"]._images
            assert len(reread["Other"]._images) == 1, reread["Other"]._images

    print("ok")


if __name__ == "__main__":
    main()
