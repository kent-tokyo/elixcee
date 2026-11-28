"""openpyxl-style object API on top of :class:`elixcee.Vm`.

Change one import to move an openpyxl script onto elixcee::

    import elixcee.openpyxl as openpyxl

    wb = openpyxl.load_workbook("input.xlsx")
    ws = wb["Data"]
    ws["B2"] = 42
    ws["C2"] = "=B2*2"          # stored as a formula, as in openpyxl
    ws.append([1, 2, 3])
    for row in ws.iter_rows(min_row=2, values_only=True):
        ...
    wb.calculate()               # elixcee extra: recalculate formulas
    wb.save("output.xlsx")

Only the commonly used part of openpyxl's surface is provided: workbooks,
worksheets, cells, values, formulas, number formats, merges, freeze panes,
row/column dimensions, hyperlinks, notes (``cell.comment``) and row/column
insertion. Anything else is
available on the underlying :class:`elixcee.Vm` through ``wb.vm``.

Differences from openpyxl, by design:

* ``load_workbook(..., data_only=False)`` returns formulas as ``"=..."``
  strings like openpyxl; ``data_only=True`` returns the computed values. Unlike
  openpyxl, elixcee can compute them: call :meth:`Workbook.calculate`.
* Font/fill/border objects are not modelled. Use ``wb.vm.set_style(...)``.
"""

from __future__ import annotations

import datetime as _dt
import re as _re
from typing import Any, Iterable, Iterator

# Set by the extension module when it registers this submodule.
_native: Any = None

__all__ = [
    "Workbook",
    "Worksheet",
    "Cell",
    "Comment",
    "Image",
    "load_workbook",
    "get_column_letter",
    "column_index_from_string",
]

_CELL_RE = _re.compile(r"^\$?([A-Za-z]{1,3})\$?(\d+)$")
_COL_RE = _re.compile(r"^\$?([A-Za-z]{1,3})$")
_ROW_RE = _re.compile(r"^\$?(\d+)$")


def get_column_letter(idx: int) -> str:
    """``1`` -> ``"A"``, ``28`` -> ``"AB"`` (openpyxl.utils.get_column_letter)."""
    if not 1 <= idx <= 16384:
        raise ValueError(f"column index {idx} is outside 1..16384")
    letters = ""
    while idx:
        idx, rem = divmod(idx - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


def column_index_from_string(letters: str) -> int:
    """``"A"`` -> ``1``, ``"AB"`` -> ``28`` (openpyxl.utils.column_index_from_string)."""
    if not letters.isalpha() or not 1 <= len(letters) <= 3:
        raise ValueError(f"invalid column letters {letters!r}")
    idx = 0
    for ch in letters.upper():
        idx = idx * 26 + ord(ch) - 64
    if idx > 16384:
        raise ValueError(f"invalid column letters {letters!r}")
    return idx


def _parse_cell(coord: str) -> tuple[int, int]:
    match = _CELL_RE.match(coord.strip())
    if not match:
        raise ValueError(f"invalid cell coordinate {coord!r}")
    return int(match.group(2)), column_index_from_string(match.group(1))


def _excel_epoch(date1904: bool) -> _dt.datetime:
    return _dt.datetime(1904, 1, 1) if date1904 else _dt.datetime(1899, 12, 30)


def _to_serial(value: Any, date1904: bool) -> tuple[float, str] | None:
    """Convert a date/datetime/time to an Excel serial and a default format."""
    if isinstance(value, _dt.datetime):
        if value.tzinfo is not None:
            value = value.replace(tzinfo=None)
        delta = value - _excel_epoch(date1904)
        return delta.total_seconds() / 86400.0, "yyyy-mm-dd h:mm:ss"
    if isinstance(value, _dt.date):
        delta = _dt.datetime(value.year, value.month, value.day) - _excel_epoch(date1904)
        return float(delta.days), "yyyy-mm-dd"
    if isinstance(value, _dt.time):
        seconds = value.hour * 3600 + value.minute * 60 + value.second + value.microsecond / 1e6
        return seconds / 86400.0, "h:mm:ss"
    return None


_DATE_TOKENS = _re.compile(r"(?<!\\)[dmyhs]", _re.IGNORECASE)


def _is_date_format(code: str | None) -> bool:
    if not code or code.lower() == "general":
        return False
    stripped = _re.sub(r'"[^"]*"|\[[^\]]*\]', "", code)
    return bool(_DATE_TOKENS.search(stripped))


def _from_serial(value: Any, code: str | None, date1904: bool) -> Any:
    if isinstance(value, bool) or not isinstance(value, (int, float)) or not _is_date_format(code):
        return value
    # Excel stores times with millisecond precision; round away float noise.
    millis = round(float(value) * 86_400_000)
    moment = _excel_epoch(date1904) + _dt.timedelta(milliseconds=millis)
    has_date = bool(_re.search(r"[dy]", code or "", _re.IGNORECASE)) or (
        "m" in (code or "").lower() and not _re.search(r"[hs]", code or "", _re.IGNORECASE)
    )
    has_time = bool(_re.search(r"[hs]", code or "", _re.IGNORECASE))
    if has_date and not has_time and moment.time() == _dt.time(0):
        return moment
    if has_time and not has_date and 0 <= float(value) < 1:
        return moment.time()
    return moment


class Comment:
    """A cell note, like ``openpyxl.comments.Comment``. *width* and *height*
    are accepted for compatibility; Excel's default box size is used."""

    def __init__(self, text: str, author: str = "", height: int = 79, width: int = 144) -> None:
        self.text = text
        self.author = author
        self.height = height
        self.width = width

    def __eq__(self, other: object) -> bool:
        return (
            isinstance(other, Comment)
            and self.text == other.text
            and self.author == other.author
        )

    def __repr__(self) -> str:
        return f"Comment(text={self.text!r}, author={self.author!r})"


class _CommentsModule:
    """Stands in for ``openpyxl.comments`` so ``openpyxl.comments.Comment`` works."""

    Comment = Comment


comments = _CommentsModule()


class Image:
    """A picture for :meth:`Worksheet.add_image`, like
    ``openpyxl.drawing.image.Image``. *img* is a file path, bytes or a binary
    file object (PNG, JPEG or GIF). Set *width*/*height* (pixels) to resize;
    ``None`` keeps the image's own size."""

    def __init__(self, img: Any) -> None:
        if hasattr(img, "read"):
            img = img.read()
        elif not isinstance(img, (bytes, bytearray)):
            img = str(img)
        self.ref = img
        self.width: int | None = None
        self.height: int | None = None
        self.anchor = "A1"
        self.description: str | None = None


class _ImageModule:
    """Stands in for ``openpyxl.drawing.image`` so ``drawing.image.Image`` works."""

    Image = Image


class _DrawingModule:
    image = _ImageModule()


drawing = _DrawingModule()


def _as_formula(text: str) -> str:
    return text if text.startswith("=") else "=" + text


class Cell:
    """One worksheet cell. Read and write :attr:`value` like openpyxl."""

    __slots__ = ("parent", "row", "column")

    def __init__(self, worksheet: "Worksheet", row: int, column: int) -> None:
        self.parent = worksheet
        self.row = row
        self.column = column

    @property
    def column_letter(self) -> str:
        return get_column_letter(self.column)

    @property
    def coordinate(self) -> str:
        return f"{self.column_letter}{self.row}"

    @property
    def value(self) -> Any:
        return self.parent._get_value(self.row, self.column)

    @value.setter
    def value(self, value: Any) -> None:
        self.parent._set_value(self.row, self.column, value)

    @property
    def number_format(self) -> str:
        return self.parent._number_format(self.row, self.column) or "General"

    @number_format.setter
    def number_format(self, code: str) -> None:
        self.parent._vm.set_number_format(self.coordinate, code, sheet=self.parent.title)

    @property
    def hyperlink(self) -> None:
        # Reading existing links is not modelled yet.
        return None

    @hyperlink.setter
    def hyperlink(self, target: str | None) -> None:
        vm = self.parent._vm
        if target is None:
            vm.remove_hyperlink(self.coordinate, sheet=self.parent.title)
        elif target.startswith("#"):
            vm.set_hyperlink(self.coordinate, location=target[1:], sheet=self.parent.title)
        else:
            vm.set_hyperlink(self.coordinate, url=target, sheet=self.parent.title)

    @property
    def comment(self) -> Comment | None:
        note = self.parent._vm.get_comment(self.coordinate, sheet=self.parent.title)
        return None if note is None else Comment(note["text"], note["author"])

    @comment.setter
    def comment(self, note: Comment | None) -> None:
        vm = self.parent._vm
        if note is None:
            vm.remove_comment(self.coordinate, sheet=self.parent.title)
        else:
            vm.set_comment(
                self.coordinate, note.text, author=note.author or "", sheet=self.parent.title
            )

    @property
    def is_date(self) -> bool:
        return _is_date_format(self.parent._number_format(self.row, self.column))

    def offset(self, row: int = 0, column: int = 0) -> "Cell":
        return self.parent.cell(self.row + row, self.column + column)

    def __repr__(self) -> str:
        return f"<Cell {self.parent.title!r}.{self.coordinate}>"


class _Dimension:
    __slots__ = ("_ws", "_key", "_axis")

    def __init__(self, ws: "Worksheet", key: Any, axis: str) -> None:
        self._ws, self._key, self._axis = ws, key, axis

    @property
    def width(self) -> float | None:
        return self._ws._vm.column_width(column_index_from_string(self._key), sheet=self._ws.title)

    @width.setter
    def width(self, value: float | None) -> None:
        self._ws._vm.set_column_width(self._key, value, sheet=self._ws.title)

    @property
    def height(self) -> float | None:
        return self._ws._vm.row_height(self._key, sheet=self._ws.title)

    @height.setter
    def height(self, value: float | None) -> None:
        self._ws._vm.set_row_height(self._key, value, sheet=self._ws.title)

    @property
    def hidden(self) -> bool:
        if self._axis == "row":
            return self._key in self._ws._vm.hidden_rows(sheet=self._ws.title)
        return column_index_from_string(self._key) in self._ws._vm.hidden_columns(sheet=self._ws.title)

    @hidden.setter
    def hidden(self, value: bool) -> None:
        if self._axis == "row":
            self._ws._vm.set_row_hidden(self._key, bool(value), sheet=self._ws.title)
        else:
            self._ws._vm.set_column_hidden(
                column_index_from_string(self._key), bool(value), sheet=self._ws.title
            )


class _Dimensions:
    def __init__(self, ws: "Worksheet", axis: str) -> None:
        self._ws, self._axis = ws, axis

    def __getitem__(self, key: Any) -> _Dimension:
        if self._axis == "column":
            if isinstance(key, int):
                key = get_column_letter(key)
            column_index_from_string(key)
            key = key.upper()
        elif not isinstance(key, int) or key < 1:
            raise KeyError(key)
        return _Dimension(self._ws, key, self._axis)


class _MergedCells:
    def __init__(self, ws: "Worksheet") -> None:
        self._ws = ws

    @property
    def ranges(self) -> list[str]:
        return list(self._ws._vm.merged_cells(sheet=self._ws.title))

    def __iter__(self) -> Iterator[str]:
        return iter(self.ranges)

    def __contains__(self, coord: str) -> bool:
        row, col = _parse_cell(coord)
        for rng in self.ranges:
            first, _, last = rng.partition(":")
            r1, c1 = _parse_cell(first)
            r2, c2 = _parse_cell(last or first)
            if r1 <= row <= r2 and c1 <= col <= c2:
                return True
        return False

    def __len__(self) -> int:
        return len(self.ranges)


class Worksheet:
    """A sheet of a :class:`Workbook`. Index it with ``ws["A1"]`` or ``ws["A1:C3"]``."""

    def __init__(self, workbook: "Workbook", title: str) -> None:
        self.parent = workbook
        self._title = title

    @property
    def _vm(self) -> Any:
        return self.parent.vm

    # ── identity ───────────────────────────────────────────────────────────
    @property
    def title(self) -> str:
        return self._title

    @title.setter
    def title(self, new: str) -> None:
        if new == self._title:
            return
        was_active = self.parent._active_title == self._title
        self._vm.rename_sheet(self._title, new)
        self._title = new
        if was_active:
            self.parent._active_title = new

    @property
    def sheet_state(self) -> str:
        return self._vm.sheet_state(self._title)

    # ── cell access ────────────────────────────────────────────────────────
    def _activate(self) -> None:
        vm = self._vm
        if vm.active_sheet() != self._title.lower():
            vm.set_sheet(self._title)

    def _get_value(self, row: int, col: int) -> Any:
        if not self.parent._data_only:
            formula = self._vm.get_range_formulas(f"{get_column_letter(col)}{row}", sheet=self._title)[0][0]
            if formula is not None:
                return _as_formula(formula)
        value = self._vm.get_range(f"{get_column_letter(col)}{row}", sheet=self._title)[0][0]
        if isinstance(value, (int, float)) and not isinstance(value, bool):
            return _from_serial(value, self._number_format(row, col), self.parent.epoch_1904)
        return value

    def _set_value(self, row: int, col: int, value: Any) -> None:
        serial = _to_serial(value, self.parent.epoch_1904)
        coord = f"{get_column_letter(col)}{row}"
        if serial is not None:
            number, code = serial
            self._vm.set_range(coord, [[number]], sheet=self._title)
            if not _is_date_format(self._number_format(row, col)):
                self._vm.set_number_format(coord, code, sheet=self._title)
            return
        if isinstance(value, _dt.timedelta):
            value = value.total_seconds() / 86400.0
        elif value is not None and not isinstance(value, (str, int, float, bool)):
            value = str(value)
        if isinstance(value, str) and value.startswith("=") and len(value) > 1:
            self._activate()
            self._vm.set_cell_formula(row, col, value)
            return
        self._vm.set_range(coord, [[value]], sheet=self._title)

    def _number_format(self, row: int, col: int) -> str | None:
        self._activate()
        return self._vm.get_cell_number_format(row, col)

    def cell(self, row: int, column: int, value: Any = None) -> Cell:
        if row < 1 or column < 1:
            raise ValueError("Row or column values must be at least 1")
        cell = Cell(self, row, column)
        if value is not None:
            cell.value = value
        return cell

    def __getitem__(self, key: str) -> Any:
        if isinstance(key, int):
            return self._row_cells(key)
        if not isinstance(key, str):
            raise TypeError("index a worksheet with a coordinate string such as 'A1'")
        if ":" not in key:
            if _COL_RE.match(key):
                return self._col_cells(column_index_from_string(key.lstrip("$")))
            if _ROW_RE.match(key):
                return self._row_cells(int(key.lstrip("$")))
            row, col = _parse_cell(key)
            return Cell(self, row, col)
        first, last = key.split(":", 1)
        if _COL_RE.match(first) and _COL_RE.match(last):
            c1, c2 = column_index_from_string(first.lstrip("$")), column_index_from_string(last.lstrip("$"))
            return tuple(self._col_cells(c) for c in range(min(c1, c2), max(c1, c2) + 1))
        if _ROW_RE.match(first) and _ROW_RE.match(last):
            r1, r2 = int(first.lstrip("$")), int(last.lstrip("$"))
            return tuple(self._row_cells(r) for r in range(min(r1, r2), max(r1, r2) + 1))
        r1, c1 = _parse_cell(first)
        r2, c2 = _parse_cell(last)
        return tuple(
            tuple(Cell(self, r, c) for c in range(min(c1, c2), max(c1, c2) + 1))
            for r in range(min(r1, r2), max(r1, r2) + 1)
        )

    def __setitem__(self, key: str, value: Any) -> None:
        row, col = _parse_cell(key)
        Cell(self, row, col).value = value

    def _row_cells(self, row: int) -> tuple[Cell, ...]:
        return tuple(Cell(self, row, c) for c in range(1, self.max_column + 1))

    def _col_cells(self, col: int) -> tuple[Cell, ...]:
        return tuple(Cell(self, r, col) for r in range(1, self.max_row + 1))

    # ── bulk access ────────────────────────────────────────────────────────
    @property
    def max_row(self) -> int:
        return self._vm.max_row(sheet=self._title) or 1

    @property
    def max_column(self) -> int:
        return self._vm.max_column(sheet=self._title) or 1

    @property
    def min_row(self) -> int:
        dim = self._vm.calculate_dimension(sheet=self._title)
        return _parse_cell(dim.split(":")[0])[0] if dim else 1

    @property
    def min_column(self) -> int:
        dim = self._vm.calculate_dimension(sheet=self._title)
        return _parse_cell(dim.split(":")[0])[1] if dim else 1

    @property
    def dimensions(self) -> str:
        return self._vm.calculate_dimension(sheet=self._title) or "A1:A1"

    def calculate_dimension(self) -> str:
        return self.dimensions

    def iter_rows(
        self,
        min_row: int | None = None,
        max_row: int | None = None,
        min_col: int | None = None,
        max_col: int | None = None,
        values_only: bool = False,
    ) -> Iterator[tuple[Any, ...]]:
        r1, r2 = min_row or 1, max_row or self.max_row
        c1, c2 = min_col or 1, max_col or self.max_column
        if r2 < r1 or c2 < c1:
            return
        if values_only:
            addr = f"{get_column_letter(c1)}{r1}:{get_column_letter(c2)}{r2}"
            values = self._vm.get_range(addr, sheet=self._title)
            formulas = None if self.parent._data_only else self._vm.get_range_formulas(addr, sheet=self._title)
            for i, row in enumerate(values):
                out = []
                for j, value in enumerate(row):
                    if formulas is not None and formulas[i][j] is not None:
                        out.append(_as_formula(formulas[i][j]))
                    elif isinstance(value, (int, float)) and not isinstance(value, bool):
                        out.append(_from_serial(value, self._number_format(r1 + i, c1 + j), self.parent.epoch_1904))
                    else:
                        out.append(value)
                yield tuple(out)
            return
        for r in range(r1, r2 + 1):
            yield tuple(Cell(self, r, c) for c in range(c1, c2 + 1))

    def iter_cols(
        self,
        min_col: int | None = None,
        max_col: int | None = None,
        min_row: int | None = None,
        max_row: int | None = None,
        values_only: bool = False,
    ) -> Iterator[tuple[Any, ...]]:
        rows = list(self.iter_rows(min_row, max_row, min_col, max_col, values_only))
        return iter(tuple(zip(*rows))) if rows else iter(())

    @property
    def rows(self) -> Iterator[tuple[Cell, ...]]:
        return self.iter_rows()

    @property
    def columns(self) -> Iterator[tuple[Cell, ...]]:
        return self.iter_cols()

    @property
    def values(self) -> Iterator[tuple[Any, ...]]:
        return self.iter_rows(values_only=True)

    def append(self, iterable: Iterable[Any] | dict) -> None:
        """Write *iterable* to the row after the last used row (openpyxl semantics).
        A dict maps column letters or 1-based numbers to values."""
        row = self._vm.max_row(sheet=self._title)
        row = 1 if row is None else row + 1
        if isinstance(iterable, dict):
            for key, value in iterable.items():
                col = column_index_from_string(key) if isinstance(key, str) else int(key)
                self.cell(row, col).value = value
            return
        for col, value in enumerate(iterable, start=1):
            if value is not None:
                self.cell(row, col).value = value

    def add_image(self, img: Image, anchor: "str | Cell | None" = None) -> None:
        """Insert *img* with its top-left corner on *anchor* (default
        ``img.anchor``, ``"A1"``). Saved on the next ``wb.save``."""
        if isinstance(anchor, Cell):
            anchor = anchor.coordinate
        cell = anchor or img.anchor or "A1"
        img.anchor = cell
        self._vm.add_image(
            img.ref,
            cell,
            width=img.width,
            height=img.height,
            description=img.description,
            sheet=self._title,
        )

    # ── structure ──────────────────────────────────────────────────────────
    def insert_rows(self, idx: int, amount: int = 1) -> None:
        self._vm.insert_rows(idx, amount, sheet=self._title)

    def delete_rows(self, idx: int, amount: int = 1) -> None:
        self._vm.delete_rows(idx, amount, sheet=self._title)

    def insert_cols(self, idx: int, amount: int = 1) -> None:
        self._vm.insert_cols(idx, amount, sheet=self._title)

    def delete_cols(self, idx: int, amount: int = 1) -> None:
        self._vm.delete_cols(idx, amount, sheet=self._title)

    def merge_cells(self, range_string: str | None = None, start_row: int | None = None,
                    start_column: int | None = None, end_row: int | None = None,
                    end_column: int | None = None) -> None:
        self._vm.merge_cells(self._range_arg(range_string, start_row, start_column, end_row, end_column),
                             sheet=self._title)

    def unmerge_cells(self, range_string: str | None = None, start_row: int | None = None,
                      start_column: int | None = None, end_row: int | None = None,
                      end_column: int | None = None) -> None:
        self._vm.unmerge_cells(self._range_arg(range_string, start_row, start_column, end_row, end_column),
                               sheet=self._title)

    @staticmethod
    def _range_arg(range_string: str | None, r1: int | None, c1: int | None,
                   r2: int | None, c2: int | None) -> str:
        if range_string:
            return range_string
        if None in (r1, c1, r2, c2):
            raise ValueError("give a range string or all of start_row/start_column/end_row/end_column")
        return f"{get_column_letter(c1)}{r1}:{get_column_letter(c2)}{r2}"  # type: ignore[arg-type]

    @property
    def merged_cells(self) -> _MergedCells:
        return _MergedCells(self)

    @property
    def freeze_panes(self) -> str | None:
        return self._vm.freeze_panes(sheet=self._title)

    @freeze_panes.setter
    def freeze_panes(self, cell: "str | Cell | None") -> None:
        if isinstance(cell, Cell):
            cell = cell.coordinate
        self._vm.set_freeze_panes(cell, sheet=self._title)

    @property
    def column_dimensions(self) -> _Dimensions:
        return _Dimensions(self, "column")

    @property
    def row_dimensions(self) -> _Dimensions:
        return _Dimensions(self, "row")

    def __iter__(self) -> Iterator[tuple[Cell, ...]]:
        return self.iter_rows()

    def __repr__(self) -> str:
        return f'<Worksheet "{self._title}">'


class Workbook:
    """A workbook. ``Workbook()`` starts empty with one sheet named ``"Sheet"``."""

    def __init__(self, *, _vm: Any = None, data_only: bool = False) -> None:
        if _vm is None:
            _vm = _native.Vm()
            _vm.rename_sheet(_vm.active_sheet(), "Sheet")
        self.vm = _vm
        self._data_only = data_only
        self._sheets: dict[str, Worksheet] = {}
        titles = self.sheetnames
        active_key = _vm.active_sheet()
        self._active_title = next((t for t in titles if t.lower() == active_key), titles[0])

    @property
    def epoch_1904(self) -> bool:
        return bool(self.vm.workbook_date1904)

    @property
    def sheetnames(self) -> list[str]:
        return list(self.vm.sheet_titles())

    def _sheet(self, title: str) -> Worksheet:
        ws = self._sheets.get(title.lower())
        if ws is None or ws.title.lower() != title.lower():
            ws = Worksheet(self, title)
            self._sheets[title.lower()] = ws
        return ws

    @property
    def worksheets(self) -> list[Worksheet]:
        return [self._sheet(t) for t in self.sheetnames]

    @property
    def active(self) -> Worksheet:
        return self[self._active_title]

    @active.setter
    def active(self, value: "Worksheet | int | str") -> None:
        titles = self.sheetnames
        if isinstance(value, int):
            value = titles[value]
        elif isinstance(value, Worksheet):
            value = value.title
        if value not in titles:
            raise ValueError(f"no sheet named {value!r}")
        self._active_title = value

    def __getitem__(self, title: str) -> Worksheet:
        for t in self.sheetnames:
            if t == title or t.lower() == title.lower():
                return self._sheet(t)
        raise KeyError(f"Worksheet {title} does not exist.")

    def __contains__(self, title: str) -> bool:
        return any(t.lower() == title.lower() for t in self.sheetnames)

    def __iter__(self) -> Iterator[Worksheet]:
        return iter(self.worksheets)

    def __len__(self) -> int:
        return len(self.sheetnames)

    def __delitem__(self, title: str) -> None:
        self.remove(self[title])

    def index(self, worksheet: Worksheet) -> int:
        return self.sheetnames.index(worksheet.title)

    def create_sheet(self, title: str | None = None, index: int | None = None) -> Worksheet:
        if title is None:
            n = 1
            while f"Sheet{n}" in self:
                n += 1
            title = f"Sheet{n}"
        if title in self:
            raise ValueError(f"a sheet named {title!r} already exists")
        current = self.vm.active_sheet()
        self.vm.set_sheet(title, index)
        if current != title.lower():
            self.vm.set_sheet(next(t for t in self.sheetnames if t.lower() == current))
        return self[title]

    def remove(self, worksheet: Worksheet) -> None:
        title = worksheet.title
        if self.vm.active_sheet() == title.lower():
            other = next(t for t in self.sheetnames if t != title)
            self.vm.set_sheet(other)
        self.vm.delete_sheet(title)
        self._sheets.pop(title.lower(), None)
        if self._active_title == title:
            self._active_title = self.sheetnames[0]

    def move_sheet(self, sheet: "Worksheet | str", offset: int = 0) -> None:
        title = sheet.title if isinstance(sheet, Worksheet) else sheet
        self.vm.move_sheet(title, self.sheetnames.index(title) + offset)

    def copy_worksheet(self, from_worksheet: Worksheet) -> Worksheet:
        n, base = 1, f"{from_worksheet.title} Copy"
        title = base
        while title in self:
            n += 1
            title = f"{base}{n}"
        self.vm.copy_sheet(from_worksheet.title, title)
        return self[title]

    @property
    def defined_names(self) -> dict[str, str]:
        return dict(self.vm.defined_names())

    def calculate(self) -> None:
        """Recalculate every supported formula (not available in openpyxl)."""
        self.vm.recalculate()

    def save(self, filename: str) -> None:
        self.vm.set_sheet(self._active_title)
        self.vm.save_workbook(str(filename))

    def close(self) -> None:
        """No-op, for openpyxl compatibility."""

    def __repr__(self) -> str:
        return f"<Workbook sheets={self.sheetnames!r}>"


def load_workbook(
    filename: Any,
    read_only: bool = False,
    keep_vba: bool = True,
    data_only: bool = False,
    keep_links: bool = True,
    rich_text: bool = False,
    **kwargs: Any,
) -> Workbook:
    """Open an ``.xlsx``/``.xlsm``/``.ods`` file (openpyxl.load_workbook).

    *read_only*, *keep_vba*, *rich_text* are accepted for compatibility; elixcee
    always preserves the VBA project of an ``.xlsm``. ``keep_links=False``
    rejects workbooks with external links instead of keeping them. Extra
    keyword arguments go to :func:`elixcee.load_workbook`.
    """
    if hasattr(filename, "read"):
        raise TypeError("pass a file path; file objects are not supported yet")
    kwargs.setdefault("external_links", "preserve" if keep_links else "reject")
    vm = _native.load_workbook(str(filename), **kwargs)
    return Workbook(_vm=vm, data_only=data_only)
