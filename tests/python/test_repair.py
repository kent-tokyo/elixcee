"""``elixcee.repair``: rebuilds damaged packages into files that validate.

A file elixcee writes is damaged in several ways at once (a truncated ZIP,
malformed XML, a dangling relationship, a duplicate sheet name); the repaired
copy must validate clean, open again, keep the data that survived, and leave
the input untouched.
"""

from __future__ import annotations

import os
import tempfile
import zipfile

import elixcee


def rewrite(src: str, dst: str, edit) -> None:
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = edit(item.filename, zin.read(item.filename))
            if data is not None:
                zout.writestr(item, data)


def main() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        path = os.path.join(tmp, "book.xlsx")
        vm = elixcee.Vm()
        vm.set_range("A1:B3", [["name", "qty"], ["a", 1], ["b", 2]])
        vm.set_sheet("Second")
        vm.set_cell(1, 1, "x")
        vm.save_workbook(path)

        # A clean file needs nothing.
        result = elixcee.repair(path)
        assert result["ok"] and result["actions"] == [], result
        assert result["output"].endswith("book.repaired.xlsx"), result
        assert os.path.exists(result["output"])

        # Several kinds of damage at once.
        broken = os.path.join(tmp, "broken.xlsx")

        def damage(name: str, data: bytes):
            if name == "xl/workbook.xml":
                return data.replace(b'name="Second"', b'name="SHEET1"')
            if name == "xl/worksheets/sheet2.xml":
                return data.replace(b"</sheetData>", b"")
            if name == "[Content_Types].xml":
                return None
            return data

        rewrite(path, broken, damage)
        assert any(f["severity"] == "error" for f in elixcee.validate(broken))
        before = open(broken, "rb").read()
        out = os.path.join(tmp, "fixed.xlsx")
        result = elixcee.repair(broken, out)
        assert result["ok"], result
        assert result["errors_before"] >= 3, result
        codes = {a["code"] for a in result["actions"]}
        for expected in ("sheet-renamed", "xml-repaired", "content-types-rebuilt"):
            assert expected in codes, (expected, result["actions"])
        assert open(broken, "rb").read() == before, "the input must not change"
        assert [f for f in elixcee.validate(out) if f["severity"] == "error"] == []
        assert elixcee.read_values(out)[1] == ["a", 1], elixcee.read_values(out)

        # Truncated download: the ZIP directory is gone.
        cut = os.path.join(tmp, "cut.xlsx")
        data = open(path, "rb").read()
        open(cut, "wb").write(data[: data.find(b"PK\x01\x02")])
        result = elixcee.repair(cut, os.path.join(tmp, "cut-fixed.xlsx"))
        assert result["ok"] and result["errors_before"] is None, result

        # The output is never the input, and is not replaced unless asked.
        for args, error in (
            ((broken, broken), ValueError),
            ((broken, out), ValueError),
            ((os.path.join(tmp, "nope.xlsx"), None), OSError),
        ):
            try:
                elixcee.repair(*args)
            except error:
                pass
            else:
                raise AssertionError(f"expected {error.__name__} for {args}")
        assert elixcee.repair(broken, out, overwrite=True)["ok"]

        text = os.path.join(tmp, "text.xlsx")
        with open(text, "w") as handle:
            handle.write("not a zip")
        try:
            elixcee.repair(text)
        except ValueError:
            pass
        else:
            raise AssertionError("expected ValueError for a non-ZIP file")
    print("repair ok")


if __name__ == "__main__":
    main()
