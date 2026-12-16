"""``elixcee.csv``: CSV to workbook and back without extra dependencies."""

from __future__ import annotations

import datetime as dt
import io
import os
import tempfile

import elixcee
import elixcee.csv as xcsv
import elixcee.openpyxl as compat

CSV_TEXT = (
    "﻿code,name,qty,price,note\r\n"
    "007,りんご,3,1.25,=SUM(1;2)\r\n"
    "0,\"pear, green\",-12,0.5,\"line1\nline2\"\r\n"
    "12345678901234567890,x,1e5,+81,\r\n"
    ",,,,\r\n"
)


def main() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        src = os.path.join(tmp, "in.csv")
        with open(src, "w", encoding="utf-8", newline="") as handle:
            handle.write(CSV_TEXT)

        vm = xcsv.read_csv(src, sheet="Data")
        assert vm.sheet_titles() == ["Data"], vm.sheet_titles()
        rows = vm.get_range("A1:E4", sheet="Data")
        assert rows[0] == ["code", "name", "qty", "price", "note"], rows
        # Leading zeros, formulas, long digit strings, exponents and "+81" stay text.
        assert rows[1] == ["007", "りんご", 3, 1.25, "=SUM(1;2)"], rows
        assert rows[2] == [0, "pear, green", -12, 0.5, "line1\nline2"], rows
        assert rows[3] == ["12345678901234567890", "x", "1e5", "+81", None], rows
        assert vm.max_row("Data") == 4  # trailing empty line dropped

        assert xcsv.read_csv(io.StringIO("1,2\n"), convert=False).get_range("A1:B1") == [["1", "2"]]

        # Round trip through xlsx: the "=" cell is still text, not a formula.
        out = os.path.join(tmp, "out.xlsx")
        xcsv.csv_to_xlsx(src, out, sheet="Data")
        assert not elixcee.validate(out), elixcee.validate(out)
        import openpyxl

        cell = openpyxl.load_workbook(out)["Data"]["E2"]
        assert cell.value == "=SUM(1;2)" and cell.data_type == "s", cell.data_type

        back = os.path.join(tmp, "back.csv")
        xcsv.xlsx_to_csv(out, back, sheet="Data")
        with open(back, encoding="utf-8", newline="") as handle:
            text = handle.read()
        assert text == CSV_TEXT.lstrip("﻿").replace(",,,,\r\n", ""), repr(text)

        # Writing a Vm: dates, booleans, floats and errors.
        wb = compat.Workbook()
        wb.active.append([dt.datetime(2026, 11, 28), dt.datetime(2026, 1, 2, 3, 4, 5), True, 2.5, "=1/0"])
        buffer = io.StringIO()
        xcsv.write_csv(wb.vm, buffer, recalculate=True)
        line = buffer.getvalue().strip()
        assert line.startswith("2026-11-28,2026-01-02 03:04:05,TRUE,2.5,"), line
        assert line.endswith("#DIV/0!"), line

        # Adding a CSV as another sheet of an existing workbook.
        vm = xcsv.read_csv(io.StringIO("a,b\n"), sheet="One")
        xcsv.read_csv(io.StringIO("1,2\n"), sheet="Two", vm=vm)
        assert vm.sheet_titles() == ["One", "Two"], vm.sheet_titles()

        # TSV: explicit functions, and .tsv paths picked up by the CSV functions.
        tsv_text = "code\tname\tqty\r\n007\tpear, green\t3\r\n"
        tsv = os.path.join(tmp, "in.tsv")
        with open(tsv, "w", encoding="utf-8", newline="") as handle:
            handle.write(tsv_text)
        for vm in (xcsv.read_tsv(tsv), xcsv.read_csv(tsv), xcsv.read_tsv(io.StringIO(tsv_text))):
            assert vm.get_range("A1:C2") == [["code", "name", "qty"], ["007", "pear, green", 3]]
        tsv_xlsx = os.path.join(tmp, "tsv.xlsx")
        xcsv.tsv_to_xlsx(tsv, tsv_xlsx)
        for convert, name in ((xcsv.xlsx_to_tsv, "a.txt"), (xcsv.xlsx_to_csv, "b.tsv")):
            path = os.path.join(tmp, name)
            convert(tsv_xlsx, path)
            with open(path, encoding="utf-8", newline="") as handle:
                assert handle.read() == tsv_text, name
        # An explicit delimiter still wins over the .tsv suffix.
        semi = os.path.join(tmp, "semi.tsv")
        xcsv.write_csv(tsv_xlsx, semi, delimiter=";")
        with open(semi, encoding="utf-8", newline="") as handle:
            assert handle.read().startswith("code;name;qty"), semi
    print("csv ok")


if __name__ == "__main__":
    main()
