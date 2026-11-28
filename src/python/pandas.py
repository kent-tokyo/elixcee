"""pandas ``read_excel`` / ``DataFrame.to_excel`` equivalents backed by elixcee.

::

    import elixcee.pandas as xp

    df = xp.read_excel("input.xlsx", sheet_name="Data")
    xp.to_excel(df, "output.xlsx", sheet_name="Data", index=False)
    xp.to_excel({"A": df1, "B": df2}, "two_sheets.xlsx")

No openpyxl or xlsxwriter install is needed. Dates come back as datetimes
when the cell has a date number format, as with pandas' openpyxl engine.
``read_excel`` returns computed formula values, or recalculates them first
with ``recalculate=True`` (pandas can only return the values the file cached).
"""

from __future__ import annotations

import datetime as _dt
import math as _math
from typing import Any, Iterable, Mapping

# Set by the extension module when it registers this submodule.
_native: Any = None
_compat: Any = None

__all__ = ["read_excel", "to_excel"]


def _pd() -> Any:
    try:
        import pandas
    except ImportError as exc:  # pragma: no cover - depends on the environment
        raise ImportError("elixcee.pandas needs pandas: pip install pandas") from exc
    return pandas


# ── writing ────────────────────────────────────────────────────────────────
def _is_missing(value: Any) -> bool:
    if value is None:
        return True
    if isinstance(value, float) and _math.isnan(value):
        return True
    # pd.NA, pd.NaT and numpy NaT all report themselves missing here.
    try:
        return bool(_pd().isna(value)) if not isinstance(value, (str, bytes, bool, int)) else False
    except (TypeError, ValueError):
        return False


def _plain(value: Any) -> Any:
    """Turn numpy/pandas scalars into the Python values ``Vm.set_range`` takes."""
    if hasattr(value, "to_pydatetime"):  # pandas.Timestamp
        value = value.to_pydatetime()
    elif hasattr(value, "item") and not isinstance(value, (str, bytes)):  # numpy scalar
        try:
            value = value.item()
        except (TypeError, ValueError):
            pass
    if isinstance(value, _dt.timedelta):
        return value.total_seconds() / 86400.0
    return value


def _header_rows(columns: Any) -> list[list[Any]]:
    if getattr(columns, "nlevels", 1) > 1:
        return [[c[level] for c in columns] for level in range(columns.nlevels)]
    return [list(columns)]


def _write_frame(
    vm: Any,
    sheet: str,
    df: Any,
    index: bool,
    header: bool,
    startrow: int,
    startcol: int,
    na_rep: Any,
    epoch_1904: bool,
) -> None:
    body = [list(row) for row in df.itertuples(index=False, name=None)]
    heads = _header_rows(df.columns) if header else []
    if index:
        idx = df.index
        levels = getattr(idx, "nlevels", 1)
        idx_rows = [list(v) if levels > 1 else [v] for v in idx]
        names = [n for n in (idx.names if levels > 1 else [idx.name])]
        body = [i + r for i, r in zip(idx_rows, body)]
        heads = [
            ([None] * levels if n < len(heads) - 1 else names) + h
            for n, h in enumerate(heads)
        ]
    matrix = heads + body
    if not matrix or not matrix[0]:
        return
    date_cells: list[tuple[int, int, str]] = []
    for r, row in enumerate(matrix):
        for c, value in enumerate(row):
            if _is_missing(value):
                row[c] = na_rep
                continue
            value = _plain(value)
            serial = _compat._to_serial(value, epoch_1904)
            if serial is not None:
                value, code = serial
                date_cells.append((r, c, code))
            elif not isinstance(value, (str, int, float, bool)):
                value = str(value)
            row[c] = value
    top, left = startrow + 1, startcol + 1
    letter = _compat.get_column_letter
    addr = f"{letter(left)}{top}:{letter(left + len(matrix[0]) - 1)}{top + len(matrix) - 1}"
    vm.set_range(addr, matrix, sheet=sheet)
    # One set_number_format call per contiguous run of same-format date cells
    # in a column, so a date column costs one call, not one per cell.
    date_cells.sort(key=lambda t: (t[1], t[0]))
    run: list[Any] = []
    for cell in date_cells + [(-2, -2, "")]:
        if run and (cell[1] != run[0][1] or cell[0] != run[-1][0] + 1 or cell[2] != run[0][2]):
            col = letter(left + run[0][1])
            vm.set_number_format(f"{col}{top + run[0][0]}:{col}{top + run[-1][0]}", run[0][2], sheet=sheet)
            run = []
        run.append(cell)


def to_excel(
    frames: Any,
    path: str,
    sheet_name: str = "Sheet1",
    index: bool = True,
    header: bool = True,
    startrow: int = 0,
    startcol: int = 0,
    na_rep: Any = None,
    freeze_panes: tuple[int, int] | None = None,
) -> None:
    """Write a DataFrame (or ``{sheet name: DataFrame}``) to a new workbook at
    *path*, like ``DataFrame.to_excel`` / ``pandas.ExcelWriter``.

    *index*, *header*, *startrow*, *startcol*, *na_rep* and *freeze_panes*
    (``(rows, cols)`` to freeze) mean the same as in pandas. MultiIndex rows and
    columns are written as several index columns / header rows.
    """
    items = list(frames.items()) if isinstance(frames, Mapping) else [(sheet_name, frames)]
    if not items:
        raise ValueError("to_excel needs at least one DataFrame")
    vm = _native.Vm()
    for n, (name, df) in enumerate(items):
        name = str(name)
        if n == 0:
            vm.rename_sheet(vm.active_sheet(), name)
        else:
            vm.set_sheet(name)
        _write_frame(vm, name, df, index, header, startrow, startcol, na_rep, False)
        if freeze_panes is not None:
            rows, cols = freeze_panes
            vm.set_freeze_panes(f"{_compat.get_column_letter(cols + 1)}{rows + 1}", sheet=name)
    vm.set_sheet(str(items[0][0]))
    vm.save_workbook(str(path))


# ── reading ────────────────────────────────────────────────────────────────
def _usecols_filter(usecols: Any, columns: list[Any]) -> list[int]:
    if usecols is None:
        return list(range(len(columns)))
    if isinstance(usecols, str):
        keep: list[int] = []
        for part in usecols.split(","):
            part = part.strip()
            if ":" in part:
                a, b = part.split(":")
                keep.extend(range(_compat.column_index_from_string(a) - 1,
                                  _compat.column_index_from_string(b)))
            else:
                keep.append(_compat.column_index_from_string(part) - 1)
        return [i for i in sorted(set(keep)) if i < len(columns)]
    if callable(usecols):
        return [i for i, c in enumerate(columns) if usecols(c)]
    wanted = list(usecols)
    return [i for i, c in enumerate(columns) if i in wanted or c in wanted]


def _dedupe(names: list[Any]) -> list[Any]:
    seen: dict[Any, int] = {}
    out = []
    for name in names:
        if name in seen:
            seen[name] += 1
            out.append(f"{name}.{seen[name]}")
        else:
            seen[name] = 0
            out.append(name)
    return out


def _read_sheet(
    ws: Any,
    header: int | None,
    index_col: Any,
    usecols: Any,
    skiprows: int,
    nrows: int | None,
) -> Any:
    pd = _pd()
    rows = [list(r) for r in ws.iter_rows(values_only=True)][skiprows:]
    while rows and all(v is None for v in rows[-1]):
        rows.pop()
    width = max((len(r) for r in rows), default=0)
    if header is None:
        columns: list[Any] = list(range(width))
        data = rows
    else:
        if header >= len(rows):
            return pd.DataFrame()
        names = rows[header]
        columns = _dedupe([f"Unnamed: {i}" if v is None else v for i, v in enumerate(names)])
        data = rows[header + 1:]
    if nrows is not None:
        data = data[:nrows]
    keep = _usecols_filter(usecols, columns)
    frame = pd.DataFrame(
        {columns[i]: pd.Series([r[i] if i < len(r) else None for r in data], dtype=None)
         for i in keep},
        columns=[columns[i] for i in keep],
    )
    frame = frame.infer_objects()
    if index_col is not None:
        cols = index_col if isinstance(index_col, (list, tuple)) else [index_col]
        keys = [frame.columns[c] if isinstance(c, int) else c for c in cols]
        frame = frame.set_index(keys if len(keys) > 1 else keys[0])
    return frame


def read_excel(
    path: str,
    sheet_name: Any = 0,
    header: int | None = 0,
    index_col: Any = None,
    usecols: Any = None,
    skiprows: int = 0,
    nrows: int | None = None,
    recalculate: bool = False,
) -> Any:
    """Read a sheet into a DataFrame, like ``pandas.read_excel``.

    *sheet_name* is a position (default 0), a name, a list of either (returns
    a dict), or ``None`` for every sheet (returns a dict). *header*,
    *index_col*, *usecols* (names, positions, a callable or ``"A:C,E"``),
    *skiprows* (a count) and *nrows* follow pandas. ``recalculate=True``
    recomputes formulas with elixcee's engine before reading.
    """
    wb = _compat.load_workbook(str(path), data_only=True)
    if recalculate:
        wb.calculate()
    titles = wb.sheetnames

    def pick(key: Any) -> str:
        return titles[key] if isinstance(key, int) else wb[key].title

    def one(key: Any) -> Any:
        return _read_sheet(wb[pick(key)], header, index_col, usecols, skiprows, nrows)

    if sheet_name is None:
        return {t: one(t) for t in titles}
    if isinstance(sheet_name, (list, tuple)):
        return {key: one(key) for key in sheet_name}
    return one(sheet_name)
