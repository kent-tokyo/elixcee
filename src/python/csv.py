"""CSV import and export for elixcee workbooks.

::

    import elixcee.csv as xcsv

    vm = xcsv.read_csv("input.csv")              # -> elixcee.Vm
    vm.save_workbook("output.xlsx")

    xcsv.write_csv("report.xlsx", "report.csv", sheet="Data")
    xcsv.csv_to_xlsx("input.csv", "output.xlsx")

Reading keeps what a spreadsheet user expects to survive the trip. Numbers
become numbers, but ``007``, ``+81 3``, ``1e5`` and similar codes stay text.
A cell that starts with ``=`` stays literal text and never runs as a formula.
Writing uses the cached (or recalculated) values. Dates are written in ISO
form, and errors are written as their Excel text (``#DIV/0!``).
"""

from __future__ import annotations

import csv as _csv
import datetime as _dt
import os as _os
import re as _re
from typing import Any, Iterable

# Set by the extension module when it registers this submodule.
_native: Any = None
_compat: Any = None

__all__ = ["read_csv", "write_csv", "csv_to_xlsx", "xlsx_to_csv"]

# Plain decimal numbers only: an optional minus sign, no leading zeros on the
# integer part (so "007" and zip codes stay text), and an optional fraction.
_NUMBER = _re.compile(r"-?(?:0|[1-9]\d*)(?:\.\d+)?\Z")
_MAX_EXACT_INT = 2**53


def _convert(text: str) -> Any:
    if text == "":
        return None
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


def _read_rows(source: Any, delimiter: str, encoding: str) -> list[list[str]]:
    if isinstance(source, (str, bytes, _os.PathLike)):
        with open(source, newline="", encoding=encoding) as handle:
            return list(_csv.reader(handle, delimiter=delimiter))
    return list(_csv.reader(source, delimiter=delimiter))


def read_csv(
    source: Any,
    *,
    sheet: str = "Sheet1",
    delimiter: str = ",",
    encoding: str = "utf-8-sig",
    convert: bool = True,
    vm: Any = None,
) -> Any:
    """Read a CSV file (path or text file object) into a sheet of a ``Vm``.

    *convert* turns plain decimal numbers into numbers (see the module doc).
    With ``convert=False`` every cell is text. Pass *vm* to add the sheet to
    an existing workbook. A new workbook is created otherwise. Returns the Vm.
    """
    rows = _read_rows(source, delimiter, encoding)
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
        [(_convert(v) if convert else (v if v != "" else None)) for v in r] + [None] * (width - len(r))
        for r in rows
    ]
    # Large files go in bands so one Python list never holds the whole sheet twice.
    band = max(1, 200_000 // width)
    last = _column_letter(width)
    for top in range(0, len(matrix), band):
        chunk = matrix[top:top + band]
        vm.set_range(f"A{top + 1}:{last}{top + len(chunk)}", chunk, sheet=sheet)
    return vm


def _format(value: Any) -> str:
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
        return repr(value)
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
    delimiter: str = ",",
    encoding: str = "utf-8",
    recalculate: bool = False,
) -> None:
    """Write one sheet of a workbook (a path or a ``Vm``) as CSV.

    *sheet* defaults to the active sheet. *dest* is a path or a text file
    object. Use ``encoding="utf-8-sig"`` when the CSV will be opened in
    Excel on Windows, which needs the BOM to detect UTF-8.
    """
    rows = [[_format(v) for v in row] for row in _rows_of(source, sheet, recalculate)]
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

