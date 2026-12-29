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
        # Shift_JIS files from Japanese Excel are read without naming the encoding;
        # other encodings take encoding=, and writing can target cp932.
        sjis = os.path.join(tmp, "sjis.csv")
        with open(sjis, "wb") as handle:
            handle.write("氏名,金額\r\n山田太郎,1000\r\n".encode("cp932"))
        assert xcsv.read_csv(sjis).get_range("A1:B2") == [["氏名", "金額"], ["山田太郎", 1000]]
        gbk = os.path.join(tmp, "gbk.tsv")
        with open(gbk, "wb") as handle:
            handle.write("姓名\t金额\r\n张伟\t1\r\n".encode("gbk"))
        assert xcsv.read_tsv(gbk, encoding="gbk").get_range("A2:B2") == [["张伟", 1]]
        sjis_out = os.path.join(tmp, "sjis_out.csv")
        xcsv.write_csv(xcsv.read_csv(sjis), sjis_out, encoding="cp932")
        with open(sjis_out, "rb") as handle:
            assert handle.read().decode("cp932") == "氏名,金額\r\n山田太郎,1000\r\n"
        # European Excel: Windows-1250 bytes, ';' delimiter, decimal comma and
        # space (or no-break space) grouping; writing back keeps the format.
        hu = os.path.join(tmp, "hu.csv")
        with open(hu, "wb") as handle:
            handle.write("Név;Összeg;Kód\r\nŐrs Ű;1 234,5;007\r\nX;1\u00a0000;1.5\r\n".encode("cp1250"))
        hu_vm = xcsv.read_csv(hu, encoding="cp1250", decimal=",", thousands=" ")
        assert hu_vm.get_range("A2:C3") == [["Őrs Ű", 1234.5, "007"], ["X", 1000, "1.5"]], hu_vm.get_range("A2:C3")
        hu_out = os.path.join(tmp, "hu_out.csv")
        xcsv.write_csv(hu_vm, hu_out, encoding="cp1250", decimal=",")
        with open(hu_out, "rb") as handle:
            assert handle.read().decode("cp1250") == "Név;Összeg;Kód\r\nŐrs Ű;1234,5;007\r\nX;1000;1.5\r\n"
        de = io.StringIO("Menge;Preis\r\n1.234;2,50\r\n1.23;12.34,5\r\n")
        assert xcsv.read_csv(de, delimiter=";", decimal=",", thousands=".").get_range("A2:B3") == [
            [1234, 2.5],
            ["1.23", "12.34,5"],
        ]

    print("csv ok")


if __name__ == "__main__":
    main()


def test_table_formats_load_after_saving():
    # A `.dbf` is binary, so it must be recognised by its name.
    with tempfile.TemporaryDirectory() as tmp:
        for extension in ("dbf", "json", "slk", "dif", "md"):
            path = os.path.join(tmp, f"t.{extension}")
            vm = elixcee.Vm()
            vm.set_range("A1:B2", [["name", "qty"], ["pear", 3]])
            vm.save_workbook(path)
            elixcee.load_workbook(path)
