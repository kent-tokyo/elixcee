"""CSV and TSV import and export for elixcee workbooks.

::

    import elixcee.csv as xcsv

    vm = xcsv.read_csv("input.csv")              # -> elixcee.Vm
    vm.save_workbook("output.xlsx")

    xcsv.write_csv("report.xlsx", "report.csv", sheet="Data")
    xcsv.csv_to_xlsx("input.csv", "output.xlsx")

    xcsv.tsv_to_xlsx("input.tsv", "output.xlsx")  # tab-separated
    xcsv.xlsx_to_tsv("report.xlsx", "report.tsv", sheet="Data")

A path ending in ``.tsv`` or ``.tab`` is read and written tab-separated
unless *delimiter* is given, so ``csv_to_xlsx("in.tsv", ...)`` also works.

Reading keeps what a spreadsheet user expects to survive the trip. Numbers
become numbers, but ``007``, ``+81 3``, ``1e5`` and similar codes stay text.
A cell that starts with ``=`` stays literal text and never runs as a formula.
Writing uses the cached (or recalculated) values. Dates are written in ISO
form, and errors are written as their Excel text (``#DIV/0!``).
"""

from __future__ import annotations

import csv as _csv
import datetime as _dt
import io as _io
import os as _os
import re as _re
from typing import Any, Iterable

# Set by the extension module when it registers this submodule.
_native: Any = None
_compat: Any = None

__all__ = [
    "read_csv",
    "write_csv",
    "csv_to_xlsx",
    "xlsx_to_csv",
    "read_tsv",
    "write_tsv",
    "tsv_to_xlsx",
    "xlsx_to_tsv",
]

_TAB_SUFFIXES = (".tsv", ".tab")


def _delimiter_for(path: Any, delimiter: str | None, decimal: str = ".") -> str:
    """Use *delimiter* if given, else a tab for ``.tsv``/``.tab`` paths, else a
    semicolon when numbers use a decimal comma (European Excel), else a comma."""
    if delimiter is not None:
        return delimiter
    if isinstance(path, (str, bytes, _os.PathLike)):
        name = _os.fsdecode(_os.fspath(path)).lower()
        if name.endswith(_TAB_SUFFIXES):
            return "\t"
    return ";" if decimal == "," else ","

# Plain decimal numbers only: an optional minus sign, no leading zeros on the
# integer part (so "007" and zip codes stay text), and an optional fraction.
_NUMBER = _re.compile(r"-?(?:0|[1-9]\d*)(?:\.\d+)?\Z")
_MAX_EXACT_INT = 2**53


_SPACES = (" ", "\u00a0", "\u202f")
_GROUPED = _re.compile(r"-?\d{1,3}(?:\x00\d{3})+(?:\.\d+)?\Z")


def _normalize(text: str, decimal: str, thousands: str | None) -> str | None:
    """*text* with ``.`` as the decimal point and no grouping, or None when it
    uses the separators wrongly (groups not of three digits, a ``.`` when
    ``,`` is the decimal separator)."""
    if thousands is not None:
        marks = _SPACES if thousands in _SPACES else (thousands,)
        for mark in marks:
            text = text.replace(mark, "\x00")
    if decimal != ".":
        if "." in text:
            return None
        text = text.replace(decimal, ".")
    if "\x00" in text:
        if not _GROUPED.match(text):
            return None
        text = text.replace("\x00", "")
    return text


def _convert(text: str, decimal: str = ".", thousands: str | None = None) -> Any:
    if text == "":
        return None
    if decimal != "." or thousands is not None:
        plain = _normalize(text, decimal, thousands)
        if plain is None:
            return text
        value = _convert(plain)
        return text if isinstance(value, str) else value
    if _NUMBER.match(text):
        if "." in text:
            return float(text)
        value = int(text)
        # Long digit strings (card or account numbers) lose precision as an
        # Excel number, so keep them as text.
        return value if abs(value) <= _MAX_EXACT_INT else text
    return text


def _column_letter(index: int) -> str:
    return _compat.get_column_letter(index)


def _decode_auto(data: bytes, source: Any) -> str:
    """A UTF-16 BOM, then UTF-8 (with or without a BOM), then Shift_JIS
    (CP932), the usual encoding of CSV files saved by Japanese Excel."""
    if data.startswith((b"\xff\xfe", b"\xfe\xff")):
        return data.decode("utf-16")
    try:
        return data.decode("utf-8-sig")
    except UnicodeDecodeError:
        pass
    try:
        return data.decode("cp932")
    except UnicodeDecodeError:
        raise ValueError(
            f"{_os.fspath(source)!s}: text is neither UTF-8 nor Shift_JIS; "
            "pass encoding= (for example 'cp1250', 'cp1252', 'gbk', 'big5' or 'euc-kr')"
        ) from None


def _read_rows(source: Any, delimiter: str, encoding: str | None) -> list[list[str]]:
    if isinstance(source, (str, bytes, _os.PathLike)):
        if encoding is None:
            with open(source, "rb") as raw:
                text = _decode_auto(raw.read(), source)
            return list(_csv.reader(_io.StringIO(text, newline=""), delimiter=delimiter))
        with open(source, newline="", encoding=encoding) as handle:
            return list(_csv.reader(handle, delimiter=delimiter))
    return list(_csv.reader(source, delimiter=delimiter))


def read_csv(
    source: Any,
    *,
    sheet: str = "Sheet1",
    delimiter: str | None = None,
    encoding: str | None = None,
    convert: bool = True,
    decimal: str = ".",
    thousands: str | None = None,
    vm: Any = None,
) -> Any:
    """Read a CSV file (path or text file object) into a sheet of a ``Vm``.

    *convert* turns plain decimal numbers into numbers (see the module doc).
    With ``convert=False`` every cell is text. Pass *vm* to add the sheet to
    an existing workbook. A new workbook is created otherwise. Returns the Vm.
    *delimiter* defaults to a tab for ``.tsv``/``.tab`` paths and a comma
    otherwise. Without *encoding*, a file is read as UTF-16 (with a BOM),
    UTF-8 (with or without a BOM) or else Shift_JIS (``cp932``); pass
    ``encoding="gbk"``, ``"big5"``, ``"euc-kr"``, ``"cp1250"`` (Central
    European), ``"cp1252"`` (Western European) and so on for other files.

    *decimal* is the decimal separator: pass ``decimal=","`` for files from
    German, French, Hungarian and most other European Excel installs, where
    the delimiter then defaults to ``;``. *thousands* is a separator to
    accept inside numbers (``"."``, ``" "`` — which also matches the no-break
    spaces Excel writes — or ``"'"``); groups must have three digits.
    """
    if len(decimal) != 1 or decimal not in ".,":
        raise ValueError("decimal must be '.' or ','")
    rows = _read_rows(source, _delimiter_for(source, delimiter, decimal), encoding)
    while rows and not any(rows[-1]):
        rows.pop()
    if vm is None:
        vm = _native.Vm()
        vm.rename_sheet(vm.active_sheet(), sheet)
    elif sheet.lower() not in [t.lower() for t in vm.sheet_titles()]:
        vm.set_sheet(sheet)
    width = max((len(r) for r in rows), default=0)
    if not rows or width == 0:
        return vm
    matrix = [
        [(_convert(v, decimal, thousands) if convert else (v if v != "" else None)) for v in r]
        + [None] * (width - len(r))
        for r in rows
    ]
    # Large files go in bands so one Python list never holds the whole sheet twice.
    band = max(1, 200_000 // width)
    last = _column_letter(width)
    for top in range(0, len(matrix), band):
        chunk = matrix[top:top + band]
        vm.set_range(f"A{top + 1}:{last}{top + len(chunk)}", chunk, sheet=sheet)
    return vm


def _format(value: Any, decimal: str = ".") -> str:
    if value is None:
        return ""
    if value is True:
        return "TRUE"
    if value is False:
        return "FALSE"
    if isinstance(value, _dt.datetime):
        if value.time() == _dt.time(0):
            return value.date().isoformat()
        return value.isoformat(sep=" ")
    if isinstance(value, (_dt.date, _dt.time)):
        return value.isoformat()
    if isinstance(value, float):
        if value.is_integer() and abs(value) < 1e15:
            return str(int(value))
        return repr(value).replace(".", decimal) if decimal != "." else repr(value)
    return str(value)


def _rows_of(source: Any, sheet: str | None, recalculate: bool) -> Iterable[tuple[Any, ...]]:
    if isinstance(source, (str, bytes, _os.PathLike)):
        wb = _compat.load_workbook(_os.fspath(source), data_only=True)
    else:
        wb = _compat.Workbook(_vm=source, data_only=True)
    if recalculate:
        wb.calculate()
    ws = wb[sheet] if sheet is not None else wb.active
    return ws.iter_rows(values_only=True)


def write_csv(
    source: Any,
    dest: Any,
    *,
    sheet: str | None = None,
    delimiter: str | None = None,
    encoding: str = "utf-8",
    recalculate: bool = False,
    decimal: str = ".",
) -> None:
    """Write one sheet of a workbook (a path or a ``Vm``) as CSV.

    *sheet* defaults to the active sheet. *dest* is a path or a text file
    object. Use ``encoding="utf-8-sig"`` when the CSV will be opened in
    Excel on Windows, which needs the BOM to detect UTF-8, or
    ``encoding="cp932"`` for tools that expect Shift_JIS. *delimiter*
    defaults to a tab for ``.tsv``/``.tab`` paths and a comma otherwise.
    ``decimal=","`` writes 3.5 as ``3,5`` (with ``;`` as the default
    delimiter), as German, French or Hungarian Excel expects; use
    ``encoding="cp1250"`` or ``"cp1252"`` for tools that need a Windows
    code page.
    """
    if len(decimal) != 1 or decimal not in ".,":
        raise ValueError("decimal must be '.' or ','")
    delimiter = _delimiter_for(dest, delimiter, decimal)
    rows = [[_format(v, decimal) for v in row] for row in _rows_of(source, sheet, recalculate)]
    while rows and not any(rows[-1]):
        rows.pop()
    if isinstance(dest, (str, bytes, _os.PathLike)):
        with open(dest, "w", newline="", encoding=encoding) as handle:
            _csv.writer(handle, delimiter=delimiter, lineterminator="\r\n").writerows(rows)
    else:
        _csv.writer(dest, delimiter=delimiter, lineterminator="\r\n").writerows(rows)


def csv_to_xlsx(source: Any, dest: str, **options: Any) -> None:
    """Convert a CSV file to ``.xlsx``. Options are those of ``read_csv``."""
    read_csv(source, **options).save_workbook(_os.fspath(dest))


def xlsx_to_csv(source: Any, dest: Any, **options: Any) -> None:
    """Convert a workbook sheet to CSV. Options are those of ``write_csv``."""
    write_csv(source, dest, **options)



def read_tsv(source: Any, **options: Any) -> Any:
    """Read a tab-separated file into a sheet. Options are those of ``read_csv``."""
    options.setdefault("delimiter", "\t")
    return read_csv(source, **options)


def write_tsv(source: Any, dest: Any, **options: Any) -> None:
    """Write one sheet as tab-separated text. Options are those of ``write_csv``."""
    options.setdefault("delimiter", "\t")
    write_csv(source, dest, **options)


def tsv_to_xlsx(source: Any, dest: str, **options: Any) -> None:
    """Convert a TSV file to ``.xlsx``. Options are those of ``read_csv``."""
    read_tsv(source, **options).save_workbook(_os.fspath(dest))


def xlsx_to_tsv(source: Any, dest: Any, **options: Any) -> None:
    """Convert a workbook sheet to TSV. Options are those of ``write_csv``."""
    write_tsv(source, dest, **options)
