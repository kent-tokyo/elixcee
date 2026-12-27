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
row/column dimensions, hyperlinks, notes (``cell.comment``), row/column
insertion, page setup / margins / print options / headers and footers, print
area and titles, tab colour, sheet visibility, defined names, and sheet /
workbook protection, row/column grouping, document properties, sheet view
options, manual page breaks and rich text (``CellRichText``). Anything else is
available on the underlying :class:`elixcee.Vm` through ``wb.vm``.

Differences from openpyxl, by design:

* ``load_workbook(..., data_only=False)`` returns formulas as ``"=..."``
  strings like openpyxl; ``data_only=True`` returns the computed values. Unlike
  openpyxl, elixcee can compute them: call :meth:`Workbook.calculate`.
* ``cell.font`` / ``fill`` / ``border`` / ``alignment`` / ``protection`` are
  read and written like openpyxl, but theme colors read back as ``None`` and
  only solid fills are supported.
"""

from __future__ import annotations

import datetime as _dt
import io as _io
import os as _os
import re as _re
import sys as _sys
import tempfile as _tempfile
import types as _types
import weakref as _weakref
import zipfile as _zipfile
from typing import Any, Iterable, Iterator

# Set by the extension module when it registers this submodule.
_native: Any = None

__all__ = [
    "Workbook",
    "Worksheet",
    "Cell",
    "Comment",
    "Image",
    "DefinedName",
    "DefinedNameDict",
    "PageMargins",
    "SheetProtection",
    "Break",
    "WorkbookProtection",
    "CellRichText",
    "TextBlock",
    "InlineFont",
    "Color",
    "Font",
    "PatternFill",
    "Side",
    "Border",
    "Alignment",
    "Protection",
    "DataValidation",
    "CellIsRule",
    "FormulaRule",
    "ColorScaleRule",
    "DataBarRule",
    "Table",
    "TableStyleInfo",
    "Reference",
    "Series",
    "BarChart",
    "LineChart",
    "AreaChart",
    "PieChart",
    "DoughnutChart",
    "ScatterChart",
    "RadarChart",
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


class DefinedName:
    """A defined name, like ``openpyxl.workbook.defined_name.DefinedName``.
    *attr_text* is the formula without ``=`` (``"Sheet1!$A$1:$B$5"``).
    Compares equal to its *attr_text* string."""

    def __init__(self, name: str, attr_text: str | None = None, localSheetId: int | None = None,
                 value: str | None = None, **kwargs: Any) -> None:
        self.name = name
        self.attr_text = attr_text if attr_text is not None else (value or "")
        self.localSheetId = localSheetId

    @property
    def value(self) -> str:
        return self.attr_text

    @property
    def destinations(self) -> Iterator[tuple[str, str]]:
        """``(sheet title, range)`` pairs the name refers to."""
        return _destinations(self.attr_text)

    def __eq__(self, other: object) -> bool:
        if isinstance(other, DefinedName):
            return (self.name, self.attr_text) == (other.name, other.attr_text)
        if isinstance(other, str):
            return self.attr_text == other
        return NotImplemented

    def __hash__(self) -> int:
        return hash((self.name, self.attr_text))

    def __str__(self) -> str:
        return self.attr_text

    def __repr__(self) -> str:
        return f"DefinedName(name={self.name!r}, attr_text={self.attr_text!r})"


def _destinations(text: str) -> Iterator[tuple[str, str]]:
    for match in _re.finditer(r"('(?:[^']|'')+'|[^,'!]+)!([^,]+)", text):
        sheet = match.group(1)
        if sheet.startswith("'"):
            sheet = sheet[1:-1].replace("''", "'")
        yield sheet, match.group(2)


class DefinedNameDict(dict):
    """``wb.defined_names`` / ``ws.defined_names``: name → :class:`DefinedName`.
    Assigning, :meth:`add` and ``del`` change the workbook."""

    def __init__(self, vm: Any, sheet: str | None, items: dict[str, str]) -> None:
        super().__init__({k: DefinedName(k, attr_text=v) for k, v in items.items()})
        self._vm = vm
        self._sheet = sheet

    def __setitem__(self, key: str, value: "DefinedName | str") -> None:
        text = value.attr_text if isinstance(value, DefinedName) else str(value)
        self._vm.set_defined_name(key, text, sheet=self._sheet)
        super().__setitem__(key, DefinedName(key, attr_text=text.lstrip("=")))

    def add(self, value: DefinedName) -> None:
        self[value.name] = value

    def __delitem__(self, key: str) -> None:
        if not self._vm.remove_defined_name(key, sheet=self._sheet):
            raise KeyError(key)
        super().pop(key, None)

    def pop(self, key: str, *default: Any) -> Any:  # type: ignore[override]
        if key in self:
            value = self[key]
            del self[key]
            return value
        if default:
            return default[0]
        raise KeyError(key)


_DOC_PROPERTIES = {
    "title": "title", "subject": "subject", "creator": "creator", "keywords": "keywords",
    "description": "description", "lastModifiedBy": "last_modified_by", "revision": "revision",
    "category": "category", "contentStatus": "content_status", "identifier": "identifier",
    "language": "language", "version": "version", "created": "created",
    "modified": "modified", "lastPrinted": "last_printed",
}
_DOC_DATES = ("created", "modified", "last_printed")


def _parse_w3cdtf(text: str) -> Any:
    try:
        if len(text) == 10:
            return _dt.datetime.fromisoformat(text)
        value = _dt.datetime.fromisoformat(text.replace("Z", "+00:00"))
        if value.tzinfo is not None:
            value = value.astimezone(_dt.timezone.utc).replace(tzinfo=None)
        return value
    except ValueError:
        return text


class DocumentProperties:
    """``wb.properties``: creator, title, subject, description, keywords,
    category, lastModifiedBy, created, modified, lastPrinted, ... Reading and
    assigning go straight to the workbook. Dates read back as naive UTC
    ``datetime`` like openpyxl. ``modified`` is not stamped on save."""

    def __init__(self, wb: "Workbook") -> None:
        object.__setattr__(self, "_wb", wb)

    def __getattr__(self, name: str) -> Any:
        key = _DOC_PROPERTIES.get(name)
        if key is None:
            raise AttributeError(name)
        value = self._wb.vm.properties().get(key)
        if value is not None and key in _DOC_DATES:
            return _parse_w3cdtf(value)
        return value

    def __setattr__(self, name: str, value: Any) -> None:
        key = _DOC_PROPERTIES.get(name)
        if key is None:
            raise AttributeError(f"DocumentProperties has no attribute {name!r}")
        if value is None:
            value = ""
        elif key not in _DOC_DATES:
            value = str(value)
        self._wb.vm.set_properties(**{key: value})


class _DefinedNameModule:
    """Stands in for ``openpyxl.workbook.defined_name``."""

    DefinedName = DefinedName
    DefinedNameDict = DefinedNameDict


_PROTECTION_FLAGS = {
    # openpyxl attribute: (Vm allow-name, openpyxl default). True = locked.
    "objects": ("edit_objects", False),
    "scenarios": ("edit_scenarios", False),
    "formatCells": ("format_cells", True),
    "formatColumns": ("format_columns", True),
    "formatRows": ("format_rows", True),
    "insertColumns": ("insert_columns", True),
    "insertRows": ("insert_rows", True),
    "insertHyperlinks": ("insert_hyperlinks", True),
    "deleteColumns": ("delete_columns", True),
    "deleteRows": ("delete_rows", True),
    "selectLockedCells": ("select_locked_cells", False),
    "selectUnlockedCells": ("select_unlocked_cells", False),
    "sort": ("sort", True),
    "autoFilter": ("auto_filter", True),
    "pivotTables": ("pivot_tables", True),
}


def hash_password(plaintext_password: str = "") -> str:
    """Excel's legacy password hash, like ``openpyxl.utils.protection.hash_password``."""
    password = 0
    for idx, char in enumerate(plaintext_password, 1):
        value = ord(char) << idx
        password ^= (value & 0x7FFF) | (value >> 15)
    password ^= len(plaintext_password)
    password ^= 0xCE4B
    return format(password & 0xFFFF, "X")


class SheetProtection:
    """``ws.protection``. As in openpyxl, ``sheet=True`` protects the sheet and
    each other flag set to ``True`` locks that action. ``password`` takes
    plain text and stores Excel's hash."""

    def __init__(self, ws: "Worksheet | None" = None, sheet: bool = False,
                 password: str | None = None, **flags: bool) -> None:
        state: dict[str, Any] = {k: d for k, (_, d) in _PROTECTION_FLAGS.items()}
        state["sheet"] = False
        state["password"] = None
        if ws is not None:
            current = ws._vm.sheet_protection(sheet=ws.title)
            if current is not None:
                allowed = set(current["allow"])
                for attr, (name, _) in _PROTECTION_FLAGS.items():
                    state[attr] = name not in allowed
                state["sheet"] = True
                state["password"] = current["password_hash"]
        object.__setattr__(self, "_ws", ws)
        object.__setattr__(self, "_state", state)
        for key, value in flags.items():
            self._check(key)
            state[key] = bool(value)
        if sheet:
            state["sheet"] = True
        if password:
            state["password"] = hash_password(password)

    @staticmethod
    def _check(name: str) -> None:
        if name not in _PROTECTION_FLAGS and name not in ("sheet", "password"):
            raise AttributeError(f"SheetProtection has no attribute {name!r}")

    def __getattr__(self, name: str) -> Any:
        if name.startswith("_"):
            raise AttributeError(name)
        self._check(name)
        return self._state[name]

    def __setattr__(self, name: str, value: Any) -> None:
        self._check(name)
        if name == "password":
            value = hash_password(value) if value else None
        elif value is not None:
            value = bool(value)
        self._state[name] = value
        self._apply()

    def set_password(self, value: str = "", already_hashed: bool = False) -> None:
        self._state["password"] = (value if already_hashed else hash_password(value)) if value else None
        self._apply()

    def enable(self) -> None:
        self.sheet = True

    def disable(self) -> None:
        self.sheet = False

    def _apply(self) -> None:
        ws = self._ws
        if ws is None:
            return
        ws._apply_protection(self._state)

    def __bool__(self) -> bool:
        return bool(self._state["sheet"])


class WorkbookProtection:
    """``wb.security``, like ``openpyxl.workbook.protection.WorkbookProtection``.
    ``workbookPassword`` takes plain text and stores Excel's hash."""

    def __init__(self, workbookPassword: str | None = None, lockStructure: bool = False,
                 lockWindows: bool = False, **kwargs: Any) -> None:
        self._wb: "Workbook | None" = None
        self._hash = hash_password(workbookPassword) if workbookPassword else None
        self._structure = bool(lockStructure)
        self._windows = bool(lockWindows)

    @property
    def workbookPassword(self) -> str | None:
        return self._hash

    @workbookPassword.setter
    def workbookPassword(self, value: str | None) -> None:
        self._hash = hash_password(value) if value else None
        self._apply()

    def set_workbook_password(self, value: str = "", already_hashed: bool = False) -> None:
        self._hash = (value if already_hashed else hash_password(value)) if value else None
        self._apply()

    @property
    def lockStructure(self) -> bool:
        return self._structure

    @lockStructure.setter
    def lockStructure(self, value: bool) -> None:
        self._structure = bool(value)
        self._apply()

    @property
    def lockWindows(self) -> bool:
        return self._windows

    @lockWindows.setter
    def lockWindows(self, value: bool) -> None:
        self._windows = bool(value)
        self._apply()

    def _apply(self) -> None:
        if self._wb is not None:
            self._wb.vm.protect_workbook(structure=self._structure, windows=self._windows,
                                         password_hash=self._hash)


class _ProtectionModule:
    WorkbookProtection = WorkbookProtection


class _WorksheetProtectionModule:
    SheetProtection = SheetProtection


class _WorkbookModule:
    defined_name = _DefinedNameModule()
    protection = _ProtectionModule()


workbook = _WorkbookModule()


_SHEET_VIEW_FIELDS = {
    "zoomScale": "zoom",
    "showGridLines": "show_grid_lines",
    "showRowColHeaders": "show_headers",
    "showZeros": "show_zeros",
    "rightToLeft": "right_to_left",
}


class _Selection:
    def __init__(self, cell: str) -> None:
        self.activeCell = self.sqref = cell


class _SheetView:
    """``ws.sheet_view``: zoomScale, showGridLines, showRowColHeaders,
    showZeros, rightToLeft."""

    def __init__(self, ws: "Worksheet") -> None:
        object.__setattr__(self, "_ws", ws)

    @property
    def selection(self) -> list:
        """The cursor cell of each pane (read only)."""
        frozen = self._ws.freeze_panes
        return [_Selection(frozen or "A1")]

    def __getattr__(self, name: str) -> Any:
        key = _SHEET_VIEW_FIELDS.get(name)
        if key is None:
            raise AttributeError(name)
        return self._ws._vm.sheet_view(sheet=self._ws.title)[key]

    def __setattr__(self, name: str, value: Any) -> None:
        key = _SHEET_VIEW_FIELDS.get(name)
        if key is None:
            raise AttributeError(f"sheet_view.{name} is not supported")
        if value is None:
            return
        value = int(value) if key == "zoom" else bool(value)
        self._ws._vm.set_sheet_view(**{key: value}, sheet=self._ws.title)


class Break:
    """A manual page break after row / column *id*, like
    ``openpyxl.worksheet.pagebreak.Break``."""

    def __init__(self, id: int = 0, min: int | None = None, max: int | None = None,
                 man: bool = True, pt: bool | None = None) -> None:
        self.id = id

    def __eq__(self, other: object) -> bool:
        return isinstance(other, Break) and other.id == self.id

    def __repr__(self) -> str:
        return f"Break(id={self.id})"


class _PageBreakList:
    """``ws.row_breaks`` / ``ws.col_breaks``: ``append(Break(id=n))``,
    ``remove(Break(id=n))``, iteration, ``len()``, ``count``, ``brk``."""

    def __init__(self, ws: "Worksheet", axis: str) -> None:
        self._ws, self._axis = ws, axis

    def _ids(self) -> list[int]:
        return list(self._ws._vm.page_breaks(sheet=self._ws.title)[self._axis])

    def _arg(self, brk: "Break | int") -> dict[str, int]:
        index = brk.id if isinstance(brk, Break) else int(brk)
        return {"row" if self._axis == "rows" else "col": index}

    def append(self, brk: "Break | int | None" = None) -> None:
        if brk is None:
            ids = self._ids()
            brk = Break(id=(max(ids) + 1) if ids else 1)
        self._ws._vm.add_page_break(**self._arg(brk), sheet=self._ws.title)

    def remove(self, brk: "Break | int") -> None:
        self._ws._vm.remove_page_break(**self._arg(brk), sheet=self._ws.title)

    @property
    def brk(self) -> tuple[Break, ...]:
        return tuple(Break(id=i) for i in self._ids())

    @property
    def count(self) -> int:
        return len(self._ids())

    def __iter__(self) -> Iterator[Break]:
        return iter(self.brk)

    def __len__(self) -> int:
        return self.count

    def __bool__(self) -> bool:
        return self.count > 0


class _PageBreakModule:
    """Stands in for ``openpyxl.worksheet.pagebreak``."""

    Break = Break
    RowBreak = _PageBreakList
    ColBreak = _PageBreakList


class _WorksheetModule:
    protection = _WorksheetProtectionModule()
    pagebreak = _PageBreakModule()


worksheet = _WorksheetModule()


class InlineFont:
    """The font of one rich-text run (``openpyxl.cell.text.InlineFont``).
    Unset attributes follow the cell's own font. *color* is a hex string
    (``"FF0000"`` or ARGB) or an object with an ``rgb`` attribute; *u* is
    ``"single"``, ``"double"``, ``"singleAccounting"`` or
    ``"doubleAccounting"``; *vertAlign* ``"superscript"``, ``"subscript"`` or
    ``"baseline"``."""

    _keys = {
        "rFont": "font",
        "charset": "charset",
        "family": "family",
        "b": "bold",
        "i": "italic",
        "strike": "strike",
        "color": "color",
        "sz": "size",
        "u": "underline",
        "vertAlign": "vert_align",
        "scheme": "scheme",
    }

    def __init__(
        self,
        rFont: str | None = None,
        charset: int | None = None,
        family: int | None = None,
        b: bool | None = None,
        i: bool | None = None,
        strike: bool | None = None,
        outline: bool | None = None,
        shadow: bool | None = None,
        condense: bool | None = None,
        extend: bool | None = None,
        color: Any = None,
        sz: float | None = None,
        u: str | None = None,
        vertAlign: str | None = None,
        scheme: str | None = None,
    ) -> None:
        self.rFont = rFont
        self.charset = charset
        self.family = family
        self.b = b
        self.i = i
        self.strike = strike
        self.outline = outline
        self.shadow = shadow
        self.condense = condense
        self.extend = extend
        self.color = color
        self.sz = sz
        self.u = u
        self.vertAlign = vertAlign
        self.scheme = scheme
        self.theme_color: int | None = None

    def _to_run(self) -> dict[str, Any]:
        run: dict[str, Any] = {}
        for attr, key in self._keys.items():
            value = getattr(self, attr)
            if value is None:
                continue
            if attr == "color" and not isinstance(value, str):
                theme = getattr(value, "theme", None)
                value = getattr(value, "rgb", None)
                if not isinstance(value, str):
                    if isinstance(theme, int):
                        run["theme_color"] = theme
                    continue
            run[key] = value
        if self.theme_color is not None and "color" not in run:
            run["theme_color"] = self.theme_color
        return run

    @classmethod
    def _from_run(cls, run: dict[str, Any]) -> "InlineFont":
        font = cls(**{attr: run.get(key) for attr, key in cls._keys.items()})
        font.theme_color = run.get("theme_color")
        return font

    def __eq__(self, other: object) -> bool:
        return isinstance(other, InlineFont) and self._to_run() == other._to_run()

    def __repr__(self) -> str:
        set_ = ", ".join(
            f"{a}={getattr(self, a)!r}" for a in self._keys if getattr(self, a) is not None
        )
        return f"InlineFont({set_})"


class TextBlock:
    """One run of rich text: *text* in *font*
    (``openpyxl.cell.rich_text.TextBlock``)."""

    __slots__ = ("font", "text")

    def __init__(self, font: InlineFont, text: str) -> None:
        self.font = font
        self.text = text

    def __eq__(self, other: object) -> bool:
        return (
            isinstance(other, TextBlock) and self.text == other.text and self.font == other.font
        )

    def __str__(self) -> str:
        return self.text

    def __repr__(self) -> str:
        return f"TextBlock text={self.text!r}, font={self.font!r}"


class CellRichText(list):
    """Text whose runs have their own fonts (``openpyxl.cell.rich_text.CellRichText``):
    a list of ``str`` (cell font) and :class:`TextBlock` items. Assign it to
    ``cell.value``; ``str(rich)`` is the plain text."""

    def __init__(self, *args: Any) -> None:
        if len(args) == 1 and isinstance(args[0], (list, tuple)):
            args = tuple(args[0])
        for item in args:
            if not isinstance(item, (str, TextBlock)):
                raise TypeError(f"CellRichText items must be str or TextBlock, not {type(item).__name__}")
        super().__init__(args)

    def __str__(self) -> str:
        return "".join(str(item) for item in self)

    def as_list(self) -> list[str]:
        return [str(item) for item in self]

    def _to_runs(self) -> list[Any]:
        runs: list[Any] = []
        for item in self:
            if isinstance(item, TextBlock):
                runs.append({"text": item.text, **item.font._to_run()})
            else:
                runs.append(str(item))
        return runs

    @classmethod
    def _from_runs(cls, runs: list[dict[str, Any]]) -> "CellRichText":
        items: list[Any] = []
        for run in runs:
            font = {k: v for k, v in run.items() if k != "text"}
            items.append(TextBlock(InlineFont._from_run(font), run["text"]) if font else run["text"])
        return cls(items)

    def __repr__(self) -> str:
        return f"CellRichText({list.__repr__(self)})"


class _RichTextModule:
    """Stands in for ``openpyxl.cell.rich_text``."""

    CellRichText = CellRichText
    TextBlock = TextBlock


class _TextModule:
    """Stands in for ``openpyxl.cell.text``."""

    InlineFont = InlineFont


class _CellModule:
    rich_text = _RichTextModule()
    text = _TextModule()
    Cell = None  # set below, once Cell exists


cell = _CellModule()


class _PageSettings:
    """Base for the page-setup views: attribute writes go to one Vm setter."""

    _fields: dict[str, str] = {}

    def __init__(self, ws: "Worksheet") -> None:
        object.__setattr__(self, "_ws", ws)

    def _current(self) -> dict[str, Any]:
        return self._ws._vm.page_setup(sheet=self._ws.title)

    def __getattr__(self, name: str) -> Any:
        fields = type(self)._fields
        if name in fields:
            return self._current()[fields[name]]
        raise AttributeError(name)

    def __setattr__(self, name: str, value: Any) -> None:
        if name not in type(self)._fields:
            raise AttributeError(f"{type(self).__name__} has no setting {name!r}")
        self._set(name, value)

    def _set(self, name: str, value: Any) -> None:
        raise NotImplementedError


class PrintPageSetup(_PageSettings):
    """``ws.page_setup``: orientation, paperSize, scale, fitToWidth,
    fitToHeight, firstPageNumber, pageOrder, blackAndWhite, draft. Setting
    fitToWidth/fitToHeight also turns fit-to-page on, and setting scale turns
    it off (openpyxl leaves that to ``sheet_properties.pageSetUpPr.fitToPage``,
    which works here too)."""

    _fields = {
        "orientation": "orientation",
        "paperSize": "paper_size",
        "scale": "scale",
        "fitToWidth": "fit_to_width",
        "fitToHeight": "fit_to_height",
        "firstPageNumber": "first_page_number",
        "pageOrder": "page_order",
        "blackAndWhite": "black_and_white",
        "draft": "draft",
    }

    def _set(self, name: str, value: Any) -> None:
        if value is None:
            return
        arg = PrintPageSetup._fields[name]
        if arg in ("paper_size", "scale", "fit_to_width", "fit_to_height", "first_page_number"):
            value = int(value)
        self._ws._vm.set_page_setup(**{arg: value}, sheet=self._ws.title)


class PageMargins(_PageSettings):
    """``ws.page_margins`` (inches). ``PageMargins(left=..., ...)`` also builds
    a value to assign with ``ws.page_margins = PageMargins(...)``."""

    _fields = {k: "margin_" + k for k in ("left", "right", "top", "bottom", "header", "footer")}

    def __init__(self, ws: "Worksheet | None" = None, left: float = 0.7, right: float = 0.7,
                 top: float = 0.75, bottom: float = 0.75, header: float = 0.3,
                 footer: float = 0.3) -> None:
        object.__setattr__(self, "_ws", ws)
        object.__setattr__(self, "_values", dict(left=left, right=right, top=top,
                                                 bottom=bottom, header=header, footer=footer))

    def __getattr__(self, name: str) -> Any:
        if self._ws is None and name in PageMargins._fields:
            return self._values[name]
        return super().__getattr__(name)

    def _set(self, name: str, value: Any) -> None:
        if self._ws is None:
            self._values[name] = value
        elif value is not None:
            self._ws._vm.set_page_margins(**{name: float(value)}, sheet=self._ws.title)


class PrintOptions(_PageSettings):
    """``ws.print_options``: gridLines, headings, horizontalCentered,
    verticalCentered."""

    _fields = {
        "gridLines": "grid_lines",
        "headings": "headings",
        "horizontalCentered": "horizontal_centered",
        "verticalCentered": "vertical_centered",
    }

    def _set(self, name: str, value: Any) -> None:
        if value is not None:
            self._ws._vm.set_print_options(**{PrintOptions._fields[name]: bool(value)},
                                           sheet=self._ws.title)


class _HeaderFooterPart:
    """One section (``.left`` / ``.center`` / ``.right``) of a header or footer."""

    def __init__(self, ws: "Worksheet", key: str) -> None:
        object.__setattr__(self, "_ws", ws)
        object.__setattr__(self, "_key", key)

    @property
    def text(self) -> str | None:
        return self._ws._vm.page_setup(sheet=self._ws.title)[self._key] or None

    @text.setter
    def text(self, value: str | None) -> None:
        self._ws._vm.set_header_footer(**{self._key: value or ""}, sheet=self._ws.title)

    def __setattr__(self, name: str, value: Any) -> None:
        if name == "text":
            object.__setattr__(self, name, value)
        # size / font / color are accepted and ignored: put Excel codes
        # (``&"Arial,Bold"&14``) in the text instead.


class _HeaderFooterItem:
    def __init__(self, ws: "Worksheet", kind: str) -> None:
        self.left = _HeaderFooterPart(ws, "left_" + kind)
        self.center = _HeaderFooterPart(ws, "center_" + kind)
        self.right = _HeaderFooterPart(ws, "right_" + kind)


class _HeaderFooter:
    def __init__(self, ws: "Worksheet") -> None:
        self.oddHeader = _HeaderFooterItem(ws, "header")
        self.oddFooter = _HeaderFooterItem(ws, "footer")


class _PageSetupProperties:
    def __init__(self, ws: "Worksheet") -> None:
        object.__setattr__(self, "_ws", ws)

    @property
    def fitToPage(self) -> bool:
        return bool(self._ws._vm.page_setup(sheet=self._ws.title)["fit_to_page"])

    @fitToPage.setter
    def fitToPage(self, value: bool) -> None:
        vm, title = self._ws._vm, self._ws.title
        current = vm.page_setup(sheet=title)
        if value and not current["fit_to_page"]:
            vm.set_page_setup(fit_to_width=current["fit_to_width"],
                              fit_to_height=current["fit_to_height"], sheet=title)
        elif not value and current["fit_to_page"]:
            vm.set_page_setup(scale=100, sheet=title)

    def __setattr__(self, name: str, value: Any) -> None:
        if name != "fitToPage":
            raise AttributeError(name)
        object.__setattr__(self, name, value)


class _SheetProperties:
    """``ws.sheet_properties``: tabColor and pageSetUpPr.fitToPage."""

    def __init__(self, ws: "Worksheet") -> None:
        object.__setattr__(self, "_ws", ws)
        object.__setattr__(self, "pageSetUpPr", _PageSetupProperties(ws))

    @property
    def tabColor(self) -> str | None:
        return self._ws._vm.tab_color(sheet=self._ws.title)

    @tabColor.setter
    def tabColor(self, value: Any) -> None:
        if value is not None and not isinstance(value, str):
            value = getattr(value, "rgb", value)
        self._ws._vm.set_tab_color(value, sheet=self._ws.title)

    def __setattr__(self, name: str, value: Any) -> None:
        if name != "tabColor":
            raise AttributeError(f"sheet_properties.{name} is not supported")
        object.__setattr__(self, name, value)


def _quote_title(title: str) -> str:
    if _re.fullmatch(r"[A-Za-z_][A-Za-z0-9_.]*", title) and not _CELL_RE.match(title):
        return title
    return "'" + title.replace("'", "''") + "'"


def _as_formula(text: str) -> str:
    return text if text.startswith("=") else "=" + text


# ── formulas ───────────────────────────────────────────────────────────────


class TokenizerError(Exception):
    """``openpyxl.formula.tokenizer.TokenizerError``."""


class TranslatorError(Exception):
    """``openpyxl.formula.translate.TranslatorError``."""


class Token:
    LITERAL, OPERAND, FUNC, ARRAY, PAREN, SEP = "LITERAL", "OPERAND", "FUNC", "ARRAY", "PAREN", "SEP"
    OP_PRE, OP_IN, OP_POST, WSPACE = "OPERATOR-PREFIX", "OPERATOR-INFIX", "OPERATOR-POSTFIX", "WHITE-SPACE"
    TEXT, NUMBER, LOGICAL, ERROR, RANGE = "TEXT", "NUMBER", "LOGICAL", "ERROR", "RANGE"
    OPEN, CLOSE, ARG, ROW = "OPEN", "CLOSE", "ARG", "ROW"

    __slots__ = ("value", "type", "subtype")

    def __init__(self, value: str, type_: str, subtype: str = "") -> None:
        self.value, self.type, self.subtype = value, type_, subtype

    def __repr__(self) -> str:
        return f"<{self.type} {self.subtype} {self.value!r}>"


_ERROR_CODES = ("#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA")
_NUMBER_RE = _re.compile(r"^(?:\d+\.?\d*|\.\d+)(?:[Ee][+-]?\d+)?$")


class Tokenizer:
    """``openpyxl.formula.Tokenizer``: the tokens of a formula in ``.items``."""

    def __init__(self, formula: str) -> None:
        self.formula = formula
        self.items: list[Token] = []
        if not formula.startswith("="):
            if formula:
                self.items.append(Token(formula, Token.LITERAL))
            return
        self._run(formula[1:])

    def _operand(self, text: str) -> None:
        if not text:
            return
        if text.startswith('"'):
            sub = Token.TEXT
        elif text.startswith("#"):
            sub = Token.ERROR
        elif _NUMBER_RE.match(text):
            sub = Token.NUMBER
        elif text.upper() in ("TRUE", "FALSE"):
            sub = Token.LOGICAL
        else:
            sub = Token.RANGE
        self.items.append(Token(text, Token.OPERAND, sub))

    def _run(self, text: str) -> None:
        word = ""
        stack: list[str] = []
        i, n = 0, len(text)
        while i < n:
            ch = text[i]
            if ch in "\"'":
                end = i + 1
                while True:
                    end = text.find(ch, end)
                    if end < 0:
                        raise TokenizerError(f"unterminated quote in ={text}")
                    if text[end + 1 : end + 2] == ch:
                        end += 2
                        continue
                    break
                word += text[i : end + 1]
                i = end + 1
                continue
            if ch == "[":
                depth, end = 0, i
                while end < n:
                    depth += {"[": 1, "]": -1}.get(text[end], 0)
                    if depth == 0:
                        break
                    end += 1
                if depth:
                    raise TokenizerError(f"unmatched '[' in ={text}")
                word += text[i : end + 1]
                i = end + 1
                continue
            if ch == "#" and not word:
                code = next((c for c in _ERROR_CODES if text.startswith(c, i)), None)
                if code:
                    self._operand(code)
                    i += len(code)
                    continue
            if ch in " \n":
                self._operand(word)
                word = ""
                end = i
                while end < n and text[end] in " \n":
                    end += 1
                self.items.append(Token(text[i:end], Token.WSPACE))
                i = end
                continue
            if ch in "+-" and len(word) > 1 and word[-1] in "Ee" and _NUMBER_RE.match(word[:-1]):
                word += ch
                i += 1
                continue
            if ch == "(":
                if word:
                    self.items.append(Token(word + "(", Token.FUNC, Token.OPEN))
                    stack.append(Token.FUNC)
                    word = ""
                else:
                    self.items.append(Token("(", Token.PAREN, Token.OPEN))
                    stack.append(Token.PAREN)
            elif ch == "{":
                self._operand(word)
                word = ""
                self.items.append(Token("{", Token.ARRAY, Token.OPEN))
                stack.append(Token.ARRAY)
            elif ch in ")}":
                self._operand(word)
                word = ""
                if not stack:
                    raise TokenizerError(f"unbalanced {ch!r} in ={text}")
                self.items.append(Token(ch, stack.pop(), Token.CLOSE))
            elif ch == ",":
                self._operand(word)
                word = ""
                if stack and stack[-1] == Token.PAREN or not stack:
                    self.items.append(Token(",", Token.OP_IN))
                else:
                    self.items.append(Token(",", Token.SEP, Token.ARG))
            elif ch == ";":
                self._operand(word)
                word = ""
                self.items.append(Token(";", Token.SEP, Token.ROW))
            elif ch in "+-*/^&=<>%":
                self._operand(word)
                word = ""
                if text[i : i + 2] in (">=", "<=", "<>"):
                    self.items.append(Token(text[i : i + 2], Token.OP_IN))
                    i += 2
                    continue
                if ch == "%":
                    self.items.append(Token(ch, Token.OP_POST))
                elif ch in "+-":
                    prev = next((t for t in reversed(self.items) if t.type != Token.WSPACE), None)
                    infix = prev is not None and (
                        prev.type in (Token.OPERAND, Token.OP_POST) or prev.subtype == Token.CLOSE
                    )
                    self.items.append(Token(ch, Token.OP_IN if infix else Token.OP_PRE))
                else:
                    self.items.append(Token(ch, Token.OP_IN))
            else:
                word += ch
            i += 1
        self._operand(word)

    def render(self) -> str:
        if not self.items:
            return ""
        if self.items[0].type == Token.LITERAL:
            return self.items[0].value
        return "=" + "".join(t.value for t in self.items)


_A1_PART_RE = _re.compile(r"^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$")


class Translator:
    """``openpyxl.formula.translate.Translator``: move a formula's relative
    references as copying it from *origin* to another cell would."""

    def __init__(self, formula: str, origin: str) -> None:
        self.row, self.col = _parse_cell(origin)
        self.tokenizer = Tokenizer(formula)

    @staticmethod
    def _shift_row(text: str, rows: int) -> str:
        if text.startswith("$"):
            return text
        row = int(text) + rows
        if not 1 <= row <= 1048576:
            raise TranslatorError("formula out of range")
        return str(row)

    @staticmethod
    def _shift_col(text: str, cols: int) -> str:
        if text.startswith("$"):
            return text
        col = column_index_from_string(text) + cols
        if not 1 <= col <= 16384:
            raise TranslatorError("formula out of range")
        return get_column_letter(col)

    @classmethod
    def _shift_range(cls, text: str, rows: int, cols: int) -> str:
        sheet, bang, ref = text.rpartition("!")
        # "@A1" (implicit intersection) and "A1#" (spill) move like "A1".
        at = "@" if ref.startswith("@") else ""
        spill = "#" if ref.endswith("#") else ""
        parts = ref[len(at) : len(ref) - len(spill)].split(":")
        out = []
        for part in parts:
            cell = _A1_PART_RE.match(part)
            if cell:
                c_abs, letters, r_abs, digits = cell.groups()
                out.append(
                    cls._shift_col(c_abs + letters, cols) + cls._shift_row(r_abs + digits, rows)
                )
            elif len(parts) == 2 and _COL_RE.match(part):
                out.append(cls._shift_col(part, cols))
            elif len(parts) == 2 and _ROW_RE.match(part):
                out.append(cls._shift_row(part, rows))
            else:
                out.append(part)  # a defined name or a structured reference
        return sheet + bang + at + ":".join(out) + spill

    def translate_formula(self, dest: str | None = None, row_delta: int = 0, col_delta: int = 0) -> str:
        items = self.tokenizer.items
        if not items:
            return ""
        if items[0].type == Token.LITERAL:
            return items[0].value
        if dest:
            row, col = _parse_cell(dest)
            row_delta, col_delta = row - self.row, col - self.col
        return "=" + "".join(
            self._shift_range(t.value, row_delta, col_delta)
            if t.type == Token.OPERAND and t.subtype == Token.RANGE
            else t.value
            for t in items
        )


# ── utils ──────────────────────────────────────────────────────────────────


# The control characters XML cannot hold, as openpyxl rejects them.
_ILLEGAL_RE = _re.compile(r"[\000-\010\013\014\016-\037]")


def _check_text(value: str) -> None:
    if _ILLEGAL_RE.search(value):
        raise IllegalCharacterError(f"{value!r} cannot be used in worksheets.")


class IllegalCharacterError(Exception):
    """``openpyxl.utils.exceptions.IllegalCharacterError``."""


class InvalidFileException(Exception):
    """``openpyxl.utils.exceptions.InvalidFileException``."""


_RANGE_PART_RE = _re.compile(r"^\$?([A-Za-z]{1,3})?\$?(\d+)?$")


def range_boundaries(range_string: str) -> tuple:
    """``"B2:C3"`` -> ``(min_col, min_row, max_col, max_row)``; whole columns
    or rows give ``None`` for the missing ends."""
    ref = range_string.rpartition("!")[2]
    first, _, last = ref.partition(":")
    bounds = []
    for part in (first, last or first):
        match = _RANGE_PART_RE.match(part)
        if not match or not any(match.groups()):
            raise ValueError(f"{range_string} is not a valid coordinate or range")
        letters, digits = match.groups()
        bounds.append(
            (column_index_from_string(letters) if letters else None, int(digits) if digits else None)
        )
    (c1, r1), (c2, r2) = bounds
    return c1, r1, c2, r2


def quote_sheetname(sheetname: str) -> str:
    """Quote a sheet name for use in a reference, as openpyxl does (always)."""
    return "'{}'".format(sheetname.replace("'", "''"))


def absolute_coordinate(coord_string: str) -> str:
    """``"A1:B2"`` -> ``"$A$1:$B$2"``."""
    def part(text: str) -> str:
        match = _RANGE_PART_RE.match(text)
        if not match:
            raise ValueError(f"{coord_string} is not a valid coordinate range")
        letters, digits = match.groups()
        return ("$" + letters.upper() if letters else "") + ("$" + digits if digits else "")

    return ":".join(part(p) for p in coord_string.split(":"))


def coordinate_from_string(coord_string: str) -> tuple[str, int]:
    row, col = _parse_cell(coord_string)
    return get_column_letter(col), row


def coordinate_to_tuple(coordinate: str) -> tuple[int, int]:
    return _parse_cell(coordinate)


def rows_from_range(range_string: str) -> Iterator[tuple[str, ...]]:
    c1, r1, c2, r2 = range_boundaries(range_string)
    for row in range(r1, r2 + 1):
        yield tuple(f"{get_column_letter(c)}{row}" for c in range(c1, c2 + 1))


def cols_from_range(range_string: str) -> Iterator[tuple[str, ...]]:
    c1, r1, c2, r2 = range_boundaries(range_string)
    for col in range(c1, c2 + 1):
        yield tuple(f"{get_column_letter(col)}{r}" for r in range(r1, r2 + 1))


def get_column_interval(start: "str | int", end: "str | int") -> list[str]:
    if isinstance(start, str):
        start = column_index_from_string(start)
    if isinstance(end, str):
        end = column_index_from_string(end)
    return [get_column_letter(i) for i in range(start, end + 1)]


CALENDAR_WINDOWS_1900 = _dt.datetime(1899, 12, 30)
CALENDAR_MAC_1904 = _dt.datetime(1904, 1, 1)


def from_excel(value: Any, epoch: _dt.datetime = CALENDAR_WINDOWS_1900, timedelta: bool = False) -> Any:
    """An Excel date serial as a ``datetime`` (``time`` below 1)."""
    if value is None:
        return None
    if timedelta:
        return _dt.timedelta(milliseconds=round(value * 86_400_000))
    day, fraction = divmod(value, 1)
    diff = _dt.timedelta(milliseconds=round(fraction * 86_400_000))
    if 0 <= value < 1 and diff.days == 0:
        return (_dt.datetime.min + diff).time()
    if 0 < value < 60 and epoch == CALENDAR_WINDOWS_1900:
        day += 1
    return epoch + _dt.timedelta(days=day) + diff


def to_excel(dt: Any, epoch: _dt.datetime = CALENDAR_WINDOWS_1900) -> Any:
    """A ``date``/``datetime``/``time`` as an Excel serial number."""
    if isinstance(dt, _dt.time):
        return (dt.hour * 3600 + dt.minute * 60 + dt.second + dt.microsecond / 1e6) / 86400
    if isinstance(dt, _dt.timedelta):
        return dt.total_seconds() / 86400
    if isinstance(dt, _dt.date) and not isinstance(dt, _dt.datetime):
        dt = _dt.datetime(dt.year, dt.month, dt.day)
    days = (dt - epoch).total_seconds() / 86400
    if 0 < days <= 60 and epoch == CALENDAR_WINDOWS_1900:
        days -= 1
    return days


def dataframe_to_rows(df: Any, index: bool = True, header: bool = True) -> Iterator[list]:
    """Rows of a pandas DataFrame, ready for ``ws.append``."""
    def clean(values: Iterable[Any]) -> list:
        return [None if v is None or (isinstance(v, float) and v != v) else
                getattr(v, "item", lambda: v)() for v in values]

    if header:
        levels = df.columns.nlevels
        for level in range(levels):
            names = df.columns.get_level_values(level).tolist()
            yield ([None] if index else []) + names
    if index:
        yield list(df.index.names)
    for label, row in zip(df.index, df.itertuples(index=False, name=None)):
        labels = list(label) if isinstance(label, tuple) else [label]
        yield (labels if index else []) + clean(row)


class CellRange:
    """``openpyxl.worksheet.cell_range.CellRange``."""

    def __init__(
        self, range_string: str | None = None, min_col: int | None = None,
        min_row: int | None = None, max_col: int | None = None,
        max_row: int | None = None, title: str | None = None,
    ) -> None:
        if range_string is not None:
            head, bang, ref = range_string.rpartition("!")
            if bang:
                title = head.strip("'").replace("''", "'")
            min_col, min_row, max_col, max_row = range_boundaries(ref)
        self.min_col, self.min_row, self.title = min_col, min_row, title
        self.max_col, self.max_row = max_col, max_row
        if self.min_col > self.max_col or self.min_row > self.max_row:
            raise ValueError(f"{self.coord} is not a valid range")

    @property
    def bounds(self) -> tuple[int, int, int, int]:
        return self.min_col, self.min_row, self.max_col, self.max_row

    @property
    def coord(self) -> str:
        first = f"{get_column_letter(self.min_col)}{self.min_row}"
        last = f"{get_column_letter(self.max_col)}{self.max_row}"
        return first if first == last else f"{first}:{last}"

    @property
    def size(self) -> dict[str, int]:
        return {"rows": self.max_row - self.min_row + 1, "columns": self.max_col - self.min_col + 1}

    def shift(self, col_shift: int = 0, row_shift: int = 0) -> None:
        if self.min_col + col_shift < 1 or self.min_row + row_shift < 1:
            raise ValueError("shift would move the range off the sheet")
        self.min_col += col_shift
        self.max_col += col_shift
        self.min_row += row_shift
        self.max_row += row_shift

    def expand(self, right: int = 0, down: int = 0, left: int = 0, up: int = 0) -> None:
        self.min_col, self.min_row = self.min_col - left, self.min_row - up
        self.max_col, self.max_row = self.max_col + right, self.max_row + down

    def shrink(self, right: int = 0, bottom: int = 0, left: int = 0, top: int = 0) -> None:
        self.min_col, self.min_row = self.min_col + left, self.min_row + top
        self.max_col, self.max_row = self.max_col - right, self.max_row - bottom

    @property
    def rows(self) -> Iterator[list[tuple[int, int]]]:
        for row in range(self.min_row, self.max_row + 1):
            yield [(row, col) for col in range(self.min_col, self.max_col + 1)]

    @property
    def cols(self) -> Iterator[list[tuple[int, int]]]:
        for col in range(self.min_col, self.max_col + 1):
            yield [(row, col) for row in range(self.min_row, self.max_row + 1)]

    def __contains__(self, coord: str) -> bool:
        other = coord if isinstance(coord, CellRange) else CellRange(coord)
        return (
            self.min_col <= other.min_col and other.max_col <= self.max_col
            and self.min_row <= other.min_row and other.max_row <= self.max_row
        )

    def __str__(self) -> str:
        return self.coord

    def __repr__(self) -> str:
        return f"<CellRange {self.coord}>"

    def __eq__(self, other: object) -> bool:
        return isinstance(other, CellRange) and self.bounds == other.bounds and self.title == other.title

    def __hash__(self) -> int:
        return hash((self.bounds, self.title))


class _FilterColumn:
    def __init__(self, colId: int, values: list[str]) -> None:
        self.colId = colId
        self.vals = list(values)


class _AutoFilter:
    """``ws.auto_filter``."""

    def __init__(self, ws: "Worksheet") -> None:
        self._ws = ws

    def _state(self) -> dict | None:
        return self._ws._vm.autofilter(sheet=self._ws.title)

    @property
    def ref(self) -> str | None:
        state = self._state()
        return None if state is None else state["ref"]

    @ref.setter
    def ref(self, value: str | None) -> None:
        if value is None:
            self._ws._vm.remove_autofilter(sheet=self._ws.title)
        else:
            self._ws._vm.add_autofilter(value, sheet=self._ws.title)

    @property
    def filterColumn(self) -> list[_FilterColumn]:
        state = self._state()
        return [] if state is None else [
            _FilterColumn(c.get("col_offset", 0), c.get("values", [])) for c in state["columns"]
        ]

    def add_filter_column(self, col_id: int, vals: Iterable[str], blank: bool = False) -> None:
        if blank:
            raise NotImplementedError("blank=True is not supported; use wb.vm.set_blank_filter")
        self._ws._vm.set_equality_filter(col_id, [str(v) for v in vals], sheet=self._ws.title)


# ── styles ─────────────────────────────────────────────────────────────────


class _Frozen:
    """A value object: openpyxl styles are replaced, not edited in place."""

    _fields: tuple[str, ...] = ()

    def _init(self, **values: Any) -> None:
        for name, value in values.items():
            object.__setattr__(self, name, value)

    def __setattr__(self, name: str, value: Any) -> None:
        raise AttributeError(
            f"{type(self).__name__} is immutable; assign a new object to the cell "
            "(or use .copy(...))"
        )

    def copy(self, **changes: Any) -> Any:
        values = {name: getattr(self, name) for name in self._fields}
        values.update(changes)
        return type(self)(**values)

    def __copy__(self) -> Any:
        return self.copy()

    def __eq__(self, other: object) -> bool:
        return type(other) is type(self) and all(
            getattr(self, n) == getattr(other, n) for n in self._fields
        )

    def __hash__(self) -> int:
        return hash(tuple(getattr(self, n) for n in self._fields))

    def __repr__(self) -> str:
        body = ", ".join(f"{n}={getattr(self, n)!r}" for n in self._fields)
        return f"{type(self).__name__}({body})"


def _plain_style(style: dict) -> dict:
    """*style* (from ``Vm.get_style``) with the different spellings of "not
    set" made equal."""
    font = dict(style["font"])
    if font["color"] == "FF000000":
        font["color"] = None
    border = {
        side: {**d, "style": None if d["style"] == "none" else d["style"]}
        for side, d in style["border"].items()
    }
    return {**style, "font": font, "border": border}


def _given(value: Any) -> Any:
    """*value* without ``None`` entries, which ``Vm.set_style`` rejects."""
    if isinstance(value, dict):
        out = {k: _given(v) for k, v in value.items() if v is not None}
        return {k: v for k, v in out.items() if v != {}}
    return value


_RESET_STYLE = {
    "font": {"bold": False, "italic": False, "underline": False, "strike": False, "color": "FF000000"},
    "fill": {"type": "none"},
    "border": {side: {"style": "none"} for side in ("left", "right", "top", "bottom", "diagonal")},
    "alignment": {"horizontal": "general", "vertical": "bottom", "wrap_text": False, "indent": 0},
    "protection": {"locked": True, "hidden": False},
}


def _argb(color: Any) -> str | None:
    if color is None:
        return None
    if isinstance(color, Color):
        return color.rgb
    text = str(color).lstrip("#").upper()
    if not _re.fullmatch(r"(?:[0-9A-F]{6}|[0-9A-F]{8})", text):
        raise ValueError(f"color must be a hex RGB or ARGB string, got {color!r}")
    return "00" + text if len(text) == 6 else text


class Color(_Frozen):
    """``openpyxl.styles.Color`` (literal RGB colors only)."""

    _fields = ("rgb",)

    def __init__(self, rgb: str = "00000000") -> None:
        self._init(rgb=_argb(rgb))


def _color(value: Any) -> Color | None:
    return None if value is None else Color(_argb(value))


class Font(_Frozen):
    """``openpyxl.styles.Font``. Unset *name*, *size* and *color* keep the
    cell's current values when assigned."""

    _fields = ("name", "size", "bold", "italic", "underline", "strike", "color")

    def __init__(
        self,
        name: str | None = None,
        size: float | None = None,
        bold: bool = False,
        italic: bool = False,
        underline: str | None = None,
        strike: bool = False,
        color: Any = None,
        sz: float | None = None,
        b: bool | None = None,
        i: bool | None = None,
        u: str | None = None,
        strikethrough: bool | None = None,
    ) -> None:
        self._init(
            name=name,
            size=sz if size is None else size,
            bold=bool(b if b is not None else bold),
            italic=bool(i if i is not None else italic),
            underline=u if underline is None else underline,
            strike=bool(strikethrough if strikethrough is not None else strike),
            color=_color(color),
        )

    b = property(lambda self: self.bold)
    i = property(lambda self: self.italic)
    u = property(lambda self: self.underline)
    sz = property(lambda self: self.size)

    def _to_dict(self, current: dict) -> dict:
        out = {
            "bold": self.bold,
            "italic": self.italic,
            "underline": self.underline not in (None, "none"),
            "strike": self.strike,
        }
        if self.name is not None:
            out["name"] = self.name
        if self.size is not None:
            out["size"] = float(self.size)
        if self.color is not None:
            out["color"] = self.color.rgb
        elif current["color"] is not None:
            out["color"] = "FF000000"
        return out

    @classmethod
    def _from_dict(cls, d: dict) -> "Font":
        return cls(
            name=d["name"], size=d["size"], bold=d["bold"], italic=d["italic"],
            underline="single" if d["underline"] else None, strike=d["strike"],
            color=d["color"],
        )


class PatternFill(_Frozen):
    """``openpyxl.styles.PatternFill``; only ``"solid"`` or no fill."""

    _fields = ("fill_type", "start_color", "end_color")

    def __init__(
        self,
        fill_type: str | None = None,
        start_color: Any = None,
        end_color: Any = None,
        patternType: str | None = None,
        fgColor: Any = None,
        bgColor: Any = None,
    ) -> None:
        self._init(
            fill_type=patternType if fill_type is None else fill_type,
            start_color=_color(fgColor if start_color is None else start_color),
            end_color=_color(bgColor if end_color is None else end_color),
        )

    patternType = property(lambda self: self.fill_type)
    fgColor = property(lambda self: self.start_color)
    bgColor = property(lambda self: self.end_color)

    def _to_dict(self, current: dict) -> dict:
        if self.fill_type in (None, "none"):
            return {"type": "none"}
        if self.fill_type != "solid":
            raise ValueError(f"only solid fills are supported, not {self.fill_type!r}")
        if self.start_color is None:
            raise ValueError("a solid fill needs start_color (or fgColor)")
        return {"type": "solid", "color": self.start_color.rgb}

    @classmethod
    def _from_dict(cls, d: dict) -> "PatternFill":
        if d["type"] != "solid":
            return cls()
        return cls("solid", start_color=d["color"])


class Side(_Frozen):
    """``openpyxl.styles.Side``. ``style=None`` removes the side."""

    _fields = ("style", "color")

    def __init__(self, style: str | None = None, color: Any = None, border_style: str | None = None) -> None:
        self._init(style=border_style if style is None else style, color=_color(color))

    border_style = property(lambda self: self.style)

    def _to_dict(self) -> dict:
        out: dict = {}
        if self.style is not None:
            out["style"] = self.style
            if self.color is not None:
                out["color"] = self.color.rgb
        return out


class Border(_Frozen):
    """``openpyxl.styles.Border``."""

    _fields = ("left", "right", "top", "bottom", "diagonal")

    def __init__(
        self,
        left: Side | None = None,
        right: Side | None = None,
        top: Side | None = None,
        bottom: Side | None = None,
        diagonal: Side | None = None,
    ) -> None:
        self._init(
            left=left or Side(), right=right or Side(), top=top or Side(),
            bottom=bottom or Side(), diagonal=diagonal or Side(),
        )

    def _to_dict(self, current: dict) -> dict:
        return {name: getattr(self, name)._to_dict() for name in self._fields}

    @classmethod
    def _from_dict(cls, d: dict) -> "Border":
        return cls(**{n: Side(d[n]["style"], d[n]["color"]) for n in cls._fields})


class Alignment(_Frozen):
    """``openpyxl.styles.Alignment`` (horizontal, vertical, wrap, indent)."""

    _fields = ("horizontal", "vertical", "wrap_text", "indent")

    def __init__(
        self,
        horizontal: str | None = None,
        vertical: str | None = None,
        wrap_text: bool | None = None,
        indent: int = 0,
        wrapText: bool | None = None,
    ) -> None:
        self._init(
            horizontal=horizontal,
            vertical=vertical,
            wrap_text=wrapText if wrap_text is None else wrap_text,
            indent=indent,
        )

    wrapText = property(lambda self: self.wrap_text)

    def _to_dict(self, current: dict) -> dict:
        return {
            "horizontal": self.horizontal or "general",
            "vertical": self.vertical or "bottom",
            "wrap_text": bool(self.wrap_text),
            "indent": int(self.indent),
        }

    @classmethod
    def _from_dict(cls, d: dict) -> "Alignment":
        return cls(
            horizontal=None if d["horizontal"] == "general" else d["horizontal"],
            vertical=None if d["vertical"] == "bottom" else d["vertical"],
            wrap_text=d["wrap_text"] or None,
            indent=d["indent"],
        )


class Protection(_Frozen):
    """``openpyxl.styles.Protection``."""

    _fields = ("locked", "hidden")

    def __init__(self, locked: bool = True, hidden: bool = False) -> None:
        self._init(locked=locked, hidden=hidden)

    def _to_dict(self, current: dict) -> dict:
        return {"locked": bool(self.locked), "hidden": bool(self.hidden)}

    @classmethod
    def _from_dict(cls, d: dict) -> "Protection":
        return cls(d["locked"], d["hidden"])


_STYLE_PARTS = {
    "font": Font,
    "fill": PatternFill,
    "border": Border,
    "alignment": Alignment,
    "protection": Protection,
}


def _style_property(part: str) -> property:
    kind = _STYLE_PARTS[part]

    def get(cell: "Cell") -> Any:
        return kind._from_dict(cell._style_dict()[part])

    def set_(cell: "Cell", value: Any) -> None:
        if not isinstance(value, kind):
            raise TypeError(f"cell.{part} must be a {kind.__name__}")
        current = cell._style_dict()[part]
        cell.parent._vm.set_style(
            cell.coordinate, sheet=cell.parent.title, **{part: value._to_dict(current)}
        )

    return property(get, set_)


# ── data validation, conditional formatting, tables ────────────────────────


class DataValidation:
    """``openpyxl.worksheet.datavalidation.DataValidation``. Add it to a sheet
    with ``ws.add_data_validation(dv)`` and give it cells with ``dv.add(...)``;
    it is written when the workbook is saved."""

    def __init__(
        self,
        type: str | None = None,
        formula1: str | None = None,
        formula2: str | None = None,
        allow_blank: bool = False,
        operator: str | None = None,
        errorStyle: str | None = None,
        errorTitle: str | None = None,
        error: str | None = None,
        promptTitle: str | None = None,
        prompt: str | None = None,
        allowBlank: bool | None = None,
        sqref: str | None = None,
    ) -> None:
        self.type = type
        self.formula1 = formula1
        self.formula2 = formula2
        self.allow_blank = allow_blank if allowBlank is None else allowBlank
        self.operator = operator
        self.errorStyle = errorStyle
        self.errorTitle = errorTitle
        self.error = error
        self.promptTitle = promptTitle
        self.prompt = prompt
        self._ranges: list[str] = sqref.split() if sqref else []

    @property
    def sqref(self) -> str:
        return " ".join(self._ranges)

    def add(self, cell: "str | Cell") -> None:
        self._ranges.append(cell.coordinate if isinstance(cell, Cell) else str(cell))


class _Rule:
    def __init__(self, kind: str, **kwargs: Any) -> None:
        self.kind = kind
        self.kwargs = kwargs


def _rule_style(font: "Font | None", fill: "PatternFill | None") -> dict:
    out: dict = {}
    if font is not None:
        out.update(bold=font.bold, italic=font.italic, underline=font.underline not in (None, "none"))
        if font.color is not None:
            out["font_color"] = font.color.rgb
    if fill is not None:
        color = fill.end_color or fill.start_color
        if color is not None:
            out["fill_color"] = color.rgb
    return out


def CellIsRule(
    operator: str | None = None,
    formula: list | None = None,
    stopIfTrue: bool | None = None,
    font: "Font | None" = None,
    border: Any = None,
    fill: "PatternFill | None" = None,
) -> _Rule:
    if border is not None:
        raise ValueError("borders in conditional formats are not supported")
    formula = [str(f) for f in formula or []]
    return _Rule(
        "cellIs",
        operator=operator,
        formula=formula[0] if formula else None,
        formula2=formula[1] if len(formula) > 1 else None,
        stop_if_true=bool(stopIfTrue),
        **_rule_style(font, fill),
    )


def FormulaRule(
    formula: list | None = None,
    stopIfTrue: bool | None = None,
    font: "Font | None" = None,
    border: Any = None,
    fill: "PatternFill | None" = None,
) -> _Rule:
    if border is not None:
        raise ValueError("borders in conditional formats are not supported")
    return _Rule(
        "expression",
        formula=str(formula[0]) if formula else None,
        stop_if_true=bool(stopIfTrue),
        **_rule_style(font, fill),
    )


class DifferentialStyle:
    """``openpyxl.styles.differential.DifferentialStyle``: the font and fill a
    conditional format applies."""

    def __init__(self, font: "Font | None" = None, fill: "PatternFill | None" = None,
                 border: Any = None) -> None:
        if border is not None:
            raise ValueError("borders in conditional formats are not supported")
        self.font, self.fill = font, fill


def Rule(
    type: str,
    dxf: DifferentialStyle | None = None,
    operator: str | None = None,
    formula: list | None = None,
    text: str | None = None,
    stopIfTrue: bool | None = None,
    rank: int | None = None,
    percent: bool | None = None,
    bottom: bool | None = None,
    aboveAverage: bool | None = None,
) -> _Rule:
    """``openpyxl.formatting.rule.Rule`` for the rule types elixcee writes."""
    formula = [str(f) for f in formula or []]
    kwargs: dict = {"stop_if_true": bool(stopIfTrue)}
    if type in ("containsText", "notContainsText", "beginsWith", "endsWith"):
        kwargs["text"] = text
    elif type == "cellIs":
        kwargs.update(operator=operator, formula=formula[0] if formula else None,
                      formula2=formula[1] if len(formula) > 1 else None)
    elif type == "expression":
        kwargs["formula"] = formula[0] if formula else None
    elif type == "top10":
        kwargs.update(rank=10 if rank is None else rank, percent=bool(percent), bottom=bool(bottom))
    elif type == "aboveAverage":
        kwargs["above"] = aboveAverage is None or bool(aboveAverage)
    elif type not in ("duplicateValues", "uniqueValues"):
        raise ValueError(f"conditional format type {type!r} is not supported")
    if dxf is not None:
        kwargs.update(_rule_style(dxf.font, dxf.fill))
    return _Rule(type, **kwargs)


def _fixed_scale(start_type: Any, mid_type: Any, mid_value: Any, end_type: Any) -> None:
    if start_type not in (None, "min") or end_type not in (None, "max"):
        raise ValueError("only min-to-max scales are supported")
    if mid_type not in (None, "percentile") or (mid_type and mid_value not in (None, 50)):
        raise ValueError("the midpoint of a color scale must be the 50th percentile")


def ColorScaleRule(
    start_type: str | None = None,
    start_value: Any = None,
    start_color: Any = None,
    mid_type: str | None = None,
    mid_value: Any = None,
    mid_color: Any = None,
    end_type: str | None = None,
    end_value: Any = None,
    end_color: Any = None,
) -> _Rule:
    _fixed_scale(start_type, mid_type, mid_value, end_type)
    colors = [_argb(c) for c in (start_color, mid_color, end_color) if c is not None]
    return _Rule("colorScale", colors=colors)


def DataBarRule(
    start_type: str | None = None,
    start_value: Any = None,
    end_type: str | None = None,
    end_value: Any = None,
    color: Any = None,
) -> _Rule:
    _fixed_scale(start_type, None, None, end_type)
    return _Rule("dataBar", color=_argb(color))


class _ConditionalFormatting:
    def __init__(self, ws: "Worksheet") -> None:
        self._ws = ws

    def add(self, range_string: str, cfRule: _Rule) -> None:
        self._ws._vm.add_conditional_format(
            range_string, cfRule.kind, sheet=self._ws.title, **cfRule.kwargs
        )


class TableStyleInfo:
    """``openpyxl.worksheet.table.TableStyleInfo``. Only *name* is applied."""

    def __init__(
        self,
        name: str | None = None,
        showFirstColumn: bool = False,
        showLastColumn: bool = False,
        showRowStripes: bool = False,
        showColumnStripes: bool = False,
    ) -> None:
        self.name = name
        self.showFirstColumn = showFirstColumn
        self.showLastColumn = showLastColumn
        self.showRowStripes = showRowStripes
        self.showColumnStripes = showColumnStripes


class Table:
    """``openpyxl.worksheet.table.Table``."""

    def __init__(
        self,
        displayName: str | None = None,
        ref: str | None = None,
        name: str | None = None,
        tableStyleInfo: TableStyleInfo | None = None,
    ) -> None:
        self.displayName = displayName or name
        self.name = name or displayName
        self.ref = ref
        self.tableStyleInfo = tableStyleInfo


# ── charts ─────────────────────────────────────────────────────────────────


class Reference:
    """``openpyxl.chart.Reference``: a rectangle of cells on a sheet."""

    def __init__(
        self,
        worksheet: "Worksheet",
        min_col: int,
        min_row: int,
        max_col: int | None = None,
        max_row: int | None = None,
    ) -> None:
        self.worksheet = worksheet
        self.min_col, self.min_row = min_col, min_row
        self.max_col = min_col if max_col is None else max_col
        self.max_row = min_row if max_row is None else max_row

    def _formula(self, min_col: int, min_row: int, max_col: int, max_row: int) -> str:
        first = f"${get_column_letter(min_col)}${min_row}"
        last = f"${get_column_letter(max_col)}${max_row}"
        area = first if first == last else f"{first}:{last}"
        return f"{_quote_title(self.worksheet.title)}!{area}"

    def __str__(self) -> str:
        return self._formula(self.min_col, self.min_row, self.max_col, self.max_row)


def _hex_color(value: Any) -> str | None:
    """The ``RRGGBB`` of a chart color given as a hex string or :class:`Color`."""
    if value is None:
        return None
    return _argb(value)[2:]


class LineProperties:
    """``openpyxl.drawing.line.LineProperties``: color and width (EMU)."""

    def __init__(self, w: int | None = None, solidFill: Any = None, noFill: bool = False) -> None:
        self.width, self.solidFill, self.noFill = w, solidFill, noFill

    w = property(lambda self: self.width, lambda self, value: setattr(self, "width", value))


class GraphicalProperties:
    """``openpyxl.chart.shapes.GraphicalProperties``."""

    def __init__(self, solidFill: Any = None, ln: LineProperties | None = None) -> None:
        self.solidFill = solidFill
        self.line = ln or LineProperties()

    ln = property(lambda self: self.line, lambda self, value: setattr(self, "line", value))


class Marker:
    """``openpyxl.chart.marker.Marker``; *symbol* such as ``"circle"``."""

    def __init__(self, symbol: str | None = None, size: int | None = None) -> None:
        self.symbol, self.size = symbol, size
        self.graphicalProperties = GraphicalProperties()


class DataPoint:
    """``openpyxl.chart.series.DataPoint``: one point with its own fill."""

    def __init__(self, idx: int = 0, spPr: GraphicalProperties | None = None, **kwargs: Any) -> None:
        self.idx = idx
        self.graphicalProperties = spPr or GraphicalProperties()


class Trendline:
    """``openpyxl.chart.trendline.Trendline``."""

    def __init__(self, trendlineType: str = "linear", **kwargs: Any) -> None:
        self.trendlineType = trendlineType


class DataLabelList:
    """``openpyxl.chart.label.DataLabelList``: what the labels show."""

    def __init__(self, showVal: bool = False, showCatName: bool = False,
                 showSerName: bool = False, showPercent: bool = False, **kwargs: Any) -> None:
        self.showVal, self.showCatName = showVal, showCatName
        self.showSerName, self.showPercent = showSerName, showPercent

    def _names(self) -> list[str]:
        flags = {"value": self.showVal, "category": self.showCatName,
                 "series_name": self.showSerName, "percent": self.showPercent}
        return [name for name, on in flags.items() if on]


class Scaling:
    """``openpyxl.chart.axis.Scaling``."""

    def __init__(self, min: float | None = None, max: float | None = None, **kwargs: Any) -> None:
        self.min, self.max = min, max


class Series:
    """``openpyxl.chart.Series``. *title* is literal text."""

    def __init__(
        self,
        values: Reference,
        xvalues: Reference | None = None,
        zvalues: Any = None,
        title: str | None = None,
        title_from_data: bool = False,
    ) -> None:
        self.values = values
        self.zvalues = zvalues
        self.graphicalProperties = GraphicalProperties()
        self.marker = Marker()
        self.smooth: bool | None = None
        self.dPt: list[DataPoint] = []
        self.trendline: Trendline | None = None
        self.xvalues = xvalues
        self.title = title
        self._title_ref: str | None = None
        if title_from_data:
            # The first cell names the series and is left out of the data.
            ref = values
            if ref.min_col == ref.max_col and ref.min_row < ref.max_row:
                self._title_ref = ref._formula(ref.min_col, ref.min_row, ref.min_col, ref.min_row)
                self.values = Reference(ref.worksheet, ref.min_col, ref.min_row + 1, ref.max_col, ref.max_row)
            else:
                raise ValueError("title_from_data needs a single column of at least two cells")


    def _style(self) -> dict:
        line = self.graphicalProperties.line
        out = {
            "fill": _hex_color(self.graphicalProperties.solidFill),
            "line": _hex_color(line.solidFill),
            "line_width": None if line.width is None else int(line.width),
            "smooth": bool(self.smooth),
            "marker": self.marker.symbol,
            "points": [(int(p.idx), _hex_color(p.graphicalProperties.solidFill))
                       for p in self.dPt if p.graphicalProperties.solidFill is not None],
            "trendline": self.trendline.trendlineType if self.trendline else None,
        }
        return {k: v for k, v in out.items() if v is not None}


class _Axis:
    def __init__(self, axId: int = 0) -> None:
        self.title: str | None = None
        self.axId = axId
        self.scaling = Scaling()
        self.number_format: str | None = None
        # openpyxl's gridlines object; None removes the lines.
        self.majorGridlines: Any = True
        self.delete = False
        self.crosses: str | None = None

    def _options(self, prefix: str) -> dict:
        out = {
            f"{prefix}_min": self.scaling.min,
            f"{prefix}_max": self.scaling.max,
            f"{prefix}_number_format": self.number_format,
            f"{prefix}_gridlines": self.majorGridlines is not None,
            f"{prefix}_hidden": bool(self.delete),
        }
        return {k: v for k, v in out.items() if v is not None}


class _Legend:
    def __init__(self) -> None:
        self.position = "r"


class _Chart:
    _type = ""

    def __init__(self) -> None:
        self.series: list[Series] = []
        self.title: str | None = None
        self.x_axis = _Axis(10)
        self.y_axis = _Axis(100)
        self.dataLabels: DataLabelList | None = None
        self._overlays: list["_Chart"] = []
        self.legend: _Legend | None = _Legend()
        self.width = 15.0  # cm, openpyxl's defaults
        self.height = 7.5
        self.anchor = "E15"
        self.style: int | None = None
        self.grouping: str | None = None
        self.overlap: int | None = None
        self._categories: Reference | None = None

    def add_data(
        self,
        data: Reference,
        from_rows: bool = False,
        titles_from_data: bool = False,
    ) -> None:
        """Add one series for each column of *data* (each row if *from_rows*)."""
        ws = data.worksheet
        lines = range(data.min_row, data.max_row + 1) if from_rows else range(data.min_col, data.max_col + 1)
        for line in lines:
            if from_rows:
                box = [data.min_col, line, data.max_col, line]
            else:
                box = [line, data.min_row, line, data.max_row]
            title_ref = None
            if titles_from_data:
                title_ref = data._formula(box[0], box[1], box[0], box[1])
                box[0 if from_rows else 1] += 1
                if box[0] > box[2] or box[1] > box[3]:
                    raise ValueError("titles_from_data leaves no data cells")
            series = Series(Reference(ws, box[0], box[1], box[2], box[3]))
            series._title_ref = title_ref
            self.series.append(series)

    def set_categories(self, labels: Reference) -> None:
        self._categories = labels

    def append(self, series: Series) -> None:
        self.series.append(series)

    def __add__(self, other: "_Chart") -> "_Chart":
        """Draw *other* over this chart (``bar + line``)."""
        if not isinstance(other, _Chart):
            return NotImplemented
        self._overlays.append(other)
        return self

    def _items(self, chart: "_Chart", categories: Any) -> list[dict]:
        items = []
        for series in chart.series:
            item = {"values": str(series.values), **series._style()}
            x = series.xvalues or categories
            if x is not None:
                item["categories"] = str(x)
            if series.zvalues is not None:
                item["sizes"] = str(series.zvalues)
            if series._title_ref is not None:
                item["title"] = "=" + series._title_ref
            elif series.title is not None:
                item["title"] = str(series.title)
            items.append(item)
        return items

    def _write(self, ws: "Worksheet") -> None:
        items = self._items(self, self._categories)
        for overlay in self._overlays:
            extra = self._items(overlay, overlay._categories or self._categories)
            for item in extra:
                item["kind"] = overlay._type
                item["secondary"] = overlay.y_axis.axId != self.y_axis.axId
            items += extra
        options = {**self.x_axis._options("x"), **self.y_axis._options("y")}
        if self.dataLabels is not None:
            options["labels"] = self.dataLabels._names()
        grouping = self.grouping
        if grouping in ("clustered", "standard"):
            grouping = None
        ws._vm.add_sheet_chart(
            self._type,
            items,
            cell=self.anchor,
            title=self.title,
            x_title=self.x_axis.title,
            y_title=self.y_axis.title,
            legend=self.legend.position if self.legend else None,
            grouping=grouping,
            horizontal=getattr(self, "type", "col") == "bar",
            width=float(self.width),
            height=float(self.height),
            sheet=ws.title,
            options=options,
        )


class BarChart(_Chart):
    """``type="col"`` draws columns, ``type="bar"`` horizontal bars."""

    _type = "bar"

    def __init__(self) -> None:
        super().__init__()
        self.type = "col"


class LineChart(_Chart):
    _type = "line"


class AreaChart(_Chart):
    _type = "area"


class PieChart(_Chart):
    _type = "pie"


class BarChart3D(BarChart):
    _type = "bar3d"


class LineChart3D(LineChart):
    _type = "line3d"


class AreaChart3D(AreaChart):
    _type = "area3d"


class PieChart3D(PieChart):
    _type = "pie3d"


class ProjectedPieChart(PieChart):
    """A pie with its small slices in a second pie."""

    _type = "ofpie"


class BubbleChart(_Chart):
    _type = "bubble"


class SurfaceChart(_Chart):
    _type = "surface"


class StockChart(_Chart):
    """Three series are high, low and close; four add the open first."""

    _type = "stock"


class DoughnutChart(_Chart):
    _type = "doughnut"


class ScatterChart(_Chart):
    _type = "scatter"


class RadarChart(_Chart):
    _type = "radar"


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

    def _style_dict(self) -> dict:
        return self.parent._vm.get_style(self.coordinate, sheet=self.parent.title)

    @property
    def _style(self) -> tuple:
        """What ``other._style = copy(cell._style)`` carries over."""
        return _plain_style(self._style_dict()), self.parent._number_format(self.row, self.column)

    @_style.setter
    def _style(self, value: tuple) -> None:
        style, code = value
        vm, title, coord = self.parent._vm, self.parent.title, self.coordinate
        vm.set_style(coord, sheet=title, **_RESET_STYLE)
        vm.set_style(coord, sheet=title, **_given(style))
        vm.set_number_format(coord, code or "General", sheet=title)

    font = _style_property("font")
    fill = _style_property("fill")
    border = _style_property("border")
    alignment = _style_property("alignment")
    protection = _style_property("protection")

    @property
    def data_type(self) -> str:
        """``"s"``, ``"n"``, ``"b"``, ``"d"`` (date), ``"f"`` (formula) or
        ``"e"`` (error), as openpyxl reports it."""
        value = self.value
        if isinstance(value, _native.ExcelError):
            return "e"
        if isinstance(value, str):
            if value.startswith("=") and len(value) > 1:
                return "f"
            return "e" if value in _ERROR_CODES else "s"
        if isinstance(value, bool):
            return "b"
        if isinstance(value, (_dt.date, _dt.time, _dt.timedelta)):
            return "d"
        return "s" if isinstance(value, CellRichText) else "n"

    @property
    def has_style(self) -> bool:
        default = self.parent._vm.get_style("XFD1048576", sheet=self.parent.title)
        return _plain_style(self._style_dict()) != _plain_style(default)

    def offset(self, row: int = 0, column: int = 0) -> "Cell":
        return self.parent.cell(self.row + row, self.column + column)

    def __repr__(self) -> str:
        return f"<Cell {self.parent.title!r}.{self.coordinate}>"


_CellModule.Cell = Cell


class WriteOnlyCell:
    """``openpyxl.cell.WriteOnlyCell``: a value with styles, for ``ws.append``."""

    def __init__(self, ws: Any = None, value: Any = None) -> None:
        self.value = value
        self.font = self.fill = self.border = self.alignment = self.protection = None
        self.number_format: str | None = None
        self.hyperlink: str | None = None
        self.comment: Comment | None = None

    def _write(self, cell: "Cell") -> None:
        cell.value = self.value
        for name in ("number_format", "font", "fill", "border", "alignment",
                     "protection", "hyperlink", "comment"):
            item = getattr(self, name)
            if item is not None:
                setattr(cell, name, item)


_CellModule.WriteOnlyCell = WriteOnlyCell


class ColumnDimension:
    """``openpyxl.worksheet.dimensions.ColumnDimension``, assigned to
    ``ws.column_dimensions[letter]``."""

    def __init__(self, worksheet: Any = None, index: str = "A", width: float | None = None,
                 hidden: bool = False, **kwargs: Any) -> None:
        self.index, self.width, self.hidden = index, width, hidden


class RowDimension:
    """``openpyxl.worksheet.dimensions.RowDimension``."""

    def __init__(self, worksheet: Any = None, index: int = 0, ht: float | None = None,
                 hidden: bool = False, height: float | None = None, **kwargs: Any) -> None:
        self.index, self.hidden = index, hidden
        self.height = ht if height is None else height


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

    # Excel fits these itself; accepted so openpyxl scripts run.
    bestFit = auto_size = property(lambda self: False, lambda self, value: None)

    @property
    def outline_level(self) -> int:
        if self._axis == "row":
            return self._ws._vm.row_outline_level(self._key, sheet=self._ws.title)
        return self._ws._vm.column_outline_level(self._key, sheet=self._ws.title)

    @outline_level.setter
    def outline_level(self, level: int) -> None:
        if self._axis == "row":
            self._ws._vm.group_rows(self._key, outline_level=int(level), sheet=self._ws.title)
        else:
            self._ws._vm.group_columns(self._key, outline_level=int(level), sheet=self._ws.title)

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

    def group(self, start: Any, end: Any = None, outline_level: int = 1, hidden: bool = False) -> None:
        """Group rows / columns *start* to *end* (openpyxl's
        ``ws.row_dimensions.group(2, 5, hidden=True)`` /
        ``ws.column_dimensions.group("B", "D")``)."""
        if self._axis == "row":
            self._ws._vm.group_rows(start, end, outline_level=outline_level, hidden=hidden,
                                    sheet=self._ws.title)
        else:
            self._ws._vm.group_columns(start, end, outline_level=outline_level, hidden=hidden,
                                       sheet=self._ws.title)

    def __getitem__(self, key: Any) -> _Dimension:
        if self._axis == "column":
            if isinstance(key, int):
                key = get_column_letter(key)
            column_index_from_string(key)
            key = key.upper()
        elif not isinstance(key, int) or key < 1:
            raise KeyError(key)
        return _Dimension(self._ws, key, self._axis)

    def __setitem__(self, key: Any, value: Any) -> None:
        target = self[key]
        size = "height" if self._axis == "row" else "width"
        if getattr(value, size) is not None:
            setattr(target, size, getattr(value, size))
        if value.hidden:
            target.hidden = True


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

    @sheet_state.setter
    def sheet_state(self, state: str) -> None:
        if state != "visible" and self.parent._active_title == self._title:
            raise ValueError(f"cannot hide the active sheet {self._title!r}; set wb.active first")
        vm = self._vm
        if state != "visible" and vm.active_sheet() == self._title.lower():
            vm.set_sheet(self.parent._active_title)
        vm.set_sheet_state(self._title, state)

    # ── cell access ────────────────────────────────────────────────────────
    def _activate(self) -> None:
        vm = self._vm
        if vm.active_sheet() != self._title.lower():
            vm.set_sheet(self._title)

    def _get_value(self, row: int, col: int) -> Any:
        formula, value, code = self._vm._cell_data(row, col, sheet=self._title)
        if formula is not None and not self.parent._data_only:
            return _as_formula(formula)
        if isinstance(value, (int, float)) and not isinstance(value, bool):
            return _from_serial(value, code, self.parent.epoch_1904)
        if isinstance(value, str) and (self.parent._rich_text or self.parent._session_rich_text):
            coord = f"{get_column_letter(col)}{row}"
            runs = self._vm.get_rich_text(coord, sheet=self._title, loaded=self.parent._rich_text)
            if runs is not None:
                return CellRichText._from_runs(runs)
        return value

    def _set_value(self, row: int, col: int, value: Any) -> None:
        coord = f"{get_column_letter(col)}{row}"
        if isinstance(value, CellRichText):
            self._vm.set_rich_text(coord, value._to_runs(), sheet=self._title)
            self.parent._session_rich_text = True
            return
        serial = _to_serial(value, self.parent.epoch_1904)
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
        if isinstance(value, str):
            _check_text(value)
        if isinstance(value, str) and value.startswith("=") and len(value) > 1:
            self._activate()
            self._vm.set_cell_formula(row, col, value)
            return
        self._vm.set_range(coord, [[value]], sheet=self._title)
        if type(value) is str and value in _ERROR_CODES:
            self._vm._mark_error_cell(row, col, sheet=self._title)

    def _number_format(self, row: int, col: int) -> str | None:
        return self._vm._cell_data(row, col, sheet=self._title)[2]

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

    def __delitem__(self, key: str) -> None:
        row, col = _parse_cell(key)
        Cell(self, row, col).value = None

    @property
    def auto_filter(self) -> _AutoFilter:
        return _AutoFilter(self)

    def move_range(
        self, cell_range: "str | CellRange", rows: int = 0, cols: int = 0, translate: bool = False
    ) -> None:
        """Move values and styles, like openpyxl: formulas keep their text
        unless *translate* is set, and other cells' references do not follow.
        (``wb.vm.move_range`` moves like Excel's cut and paste instead.)"""
        if isinstance(cell_range, str):
            cell_range = CellRange(cell_range)
        if not rows and not cols:
            return
        if cell_range.min_row + rows < 1 or cell_range.min_col + cols < 1:
            raise ValueError("the range cannot move off the sheet")
        vm, title = self._vm, self._title
        default = _plain_style(vm.get_style("XFD1048576", sheet=title))

        def read(row: int, col: int) -> tuple:
            formula, value, code = vm._cell_data(row, col, sheet=title)
            style = _plain_style(vm.get_style(f"{get_column_letter(col)}{row}", sheet=title))
            return formula, value, code, style

        def restyle(coord: str, code: str | None, style: dict, old: tuple) -> None:
            if style != old[3]:
                vm.set_style(coord, sheet=title, **_RESET_STYLE)
                if style != default:
                    vm.set_style(coord, sheet=title, **_given(style))
            if code != old[2]:
                vm.set_number_format(coord, code or "General", sheet=title)

        row_order = range(cell_range.min_row, cell_range.max_row + 1)
        col_order = range(cell_range.min_col, cell_range.max_col + 1)
        # Walk away from the destination so overlapping cells are read first.
        for r in reversed(row_order) if rows > 0 else row_order:
            for c in reversed(col_order) if cols > 0 else col_order:
                source = f"{get_column_letter(c)}{r}"
                target = f"{get_column_letter(c + cols)}{r + rows}"
                moved = read(r, c)
                formula, value, code, style = moved
                restyle(target, code, style, read(r + rows, c + cols))
                if formula is not None:
                    text = _as_formula(formula)
                    if translate:
                        text = Translator(text, source).translate_formula(target)
                    self._set_value(r + rows, c + cols, text)
                else:
                    vm.set_range(target, [[value]], sheet=title)
                vm.set_range(source, [[None]], sheet=title)
                restyle(source, None, default, moved)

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
            codes = self._vm._number_formats(sheet=self._title)
            for i, row in enumerate(values):
                out = []
                for j, value in enumerate(row):
                    if formulas is not None and formulas[i][j] is not None:
                        out.append(_as_formula(formulas[i][j]))
                    elif isinstance(value, (int, float)) and not isinstance(value, bool):
                        out.append(_from_serial(value, codes.get((r1 + i, c1 + j)), self.parent.epoch_1904))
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
        values = list(iterable)
        if any(isinstance(v, WriteOnlyCell) for v in values):
            for col, value in enumerate(values, start=1):
                if isinstance(value, WriteOnlyCell):
                    value._write(self.cell(row, col))
                elif value is not None:
                    self.cell(row, col).value = value
            return
        # A row of plain values is written in one call. Formulas, dates and
        # rich text need the per-cell path.
        if all(
            v is None
            or type(v) in (int, float, bool)
            or (type(v) is str and not v.startswith(("=", "#")))
            for v in values
        ):
            for v in values:
                if type(v) is str:
                    _check_text(v)
            if any(v is not None for v in values):
                self._vm.append_row(values, sheet=self._title)
            return
        for col, value in enumerate(values, start=1):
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

    def add_chart(self, chart: _Chart, anchor: "str | Cell | None" = None) -> None:
        """Place *chart* with its top-left corner on *anchor* (default
        ``chart.anchor``, ``"E15"``). It is written on the next ``wb.save``."""
        if isinstance(anchor, Cell):
            anchor = anchor.coordinate
        chart.anchor = anchor or chart.anchor
        if not chart.series:
            raise ValueError("the chart has no series; call add_data first")
        self.parent._charts.append((self, chart))

    def add_data_validation(self, data_validation: DataValidation) -> None:
        """Attach *data_validation*; its ranges are written on ``wb.save``."""
        self.parent._validations.append((self, data_validation, 0))

    @property
    def conditional_formatting(self) -> _ConditionalFormatting:
        return _ConditionalFormatting(self)

    def add_table(self, table: Table) -> None:
        """Create a table over ``table.ref``; its header cells must be filled."""
        if table.ref is None or table.displayName is None:
            raise ValueError("a table needs a displayName and a ref")
        style = table.tableStyleInfo.name if table.tableStyleInfo else None
        self._vm.create_table(
            table.ref, sheet=self._title, name=table.name,
            display_name=table.displayName, style_name=style,
        )

    @property
    def tables(self) -> dict[str, Table]:
        return {
            t["display_name"]: Table(
                t["display_name"], t["ref"], name=t["name"],
                tableStyleInfo=TableStyleInfo(t["style_name"]) if t["style_name"] else None,
            )
            for t in self._vm.tables(sheet=self._title)
        }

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

    # ── printing and sheet settings ────────────────────────────────────────
    @property
    def page_setup(self) -> PrintPageSetup:
        return PrintPageSetup(self)

    @property
    def page_margins(self) -> PageMargins:
        return PageMargins(self)

    @page_margins.setter
    def page_margins(self, value: PageMargins) -> None:
        self._vm.set_page_margins(**{k: getattr(value, k) for k in PageMargins._fields},
                                  sheet=self._title)

    @property
    def print_options(self) -> PrintOptions:
        return PrintOptions(self)

    @property
    def header_footer(self) -> _HeaderFooter:
        return _HeaderFooter(self)

    @property
    def oddHeader(self) -> _HeaderFooterItem:
        return _HeaderFooterItem(self, "header")

    @property
    def oddFooter(self) -> _HeaderFooterItem:
        return _HeaderFooterItem(self, "footer")

    @property
    def sheet_view(self) -> _SheetView:
        return _SheetView(self)

    @property
    def row_breaks(self) -> _PageBreakList:
        return _PageBreakList(self, "rows")

    @property
    def col_breaks(self) -> _PageBreakList:
        return _PageBreakList(self, "cols")

    @property
    def page_breaks(self) -> tuple[_PageBreakList, _PageBreakList]:
        return (self.row_breaks, self.col_breaks)

    @property
    def protection(self) -> SheetProtection:
        return SheetProtection(self)

    @protection.setter
    def protection(self, value: SheetProtection) -> None:
        self._apply_protection(value._state)

    def _apply_protection(self, state: dict[str, Any]) -> None:
        if not state["sheet"]:
            self._vm.unprotect_sheet(sheet=self._title)
            return
        allow = [name for attr, (name, _) in _PROTECTION_FLAGS.items() if not state[attr]]
        self._vm.protect_sheet(allow=allow, password_hash=state["password"], sheet=self._title)

    @property
    def sheet_properties(self) -> _SheetProperties:
        return _SheetProperties(self)

    @property
    def print_area(self) -> str | None:
        area = self._vm.page_setup(sheet=self._title)["print_area"]
        return f"{_quote_title(self._title)}!{area}" if area else None

    @print_area.setter
    def print_area(self, value: "str | list[str] | None") -> None:
        if isinstance(value, (list, tuple)):
            value = ",".join(value)
        self._vm.set_print_area(value, sheet=self._title)

    @property
    def print_title_rows(self) -> str | None:
        rows = self._vm.page_setup(sheet=self._title)["print_title_rows"]
        return rows.replace("$", "") if rows else None

    @print_title_rows.setter
    def print_title_rows(self, value: str | None) -> None:
        self._vm.set_print_titles(rows=value or "", sheet=self._title)

    @property
    def print_title_cols(self) -> str | None:
        cols = self._vm.page_setup(sheet=self._title)["print_title_cols"]
        return cols.replace("$", "") if cols else None

    @print_title_cols.setter
    def print_title_cols(self, value: str | None) -> None:
        self._vm.set_print_titles(cols=value or "", sheet=self._title)

    @property
    def defined_names(self) -> DefinedNameDict:
        """Names local to this sheet; assigning and ``del`` change them."""
        return DefinedNameDict(self._vm, self._title, self._vm._local_defined_names(self._title))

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

    def __init__(
        self, write_only: bool = False, *, _vm: Any = None, data_only: bool = False,
        rich_text: bool = False, iso_dates: bool = False,
    ) -> None:
        self._loaded = _vm is not None
        # Save as .xltx/.xltm to write a template; the file name decides.
        self.template = False
        if _vm is None:
            _vm = _native.Vm()
            _vm.rename_sheet(_vm.active_sheet(), "Sheet")
        self.vm = _vm
        self.write_only = write_only
        # A write-only workbook starts without sheets: the first one created
        # takes over the default sheet.
        self._placeholder = write_only
        self._data_only = data_only
        # Return the loaded file's rich text as CellRichText (openpyxl's
        # load_workbook(rich_text=True)); rich text set in this session always is.
        self._rich_text = rich_text
        self._session_rich_text = False
        # (sheet, DataValidation, number of its ranges already written)
        self._validations: list[tuple] = []
        # Charts waiting to be written by the next save.
        self._charts: list[tuple] = []
        # Suffix of the loaded file, used when saving to a file object.
        self._suffix = ".xlsx"
        self._sheets: dict[str, Worksheet] = {}
        titles = self.sheetnames
        active_key = _vm.active_sheet()
        self._active_title = next((t for t in titles if t.lower() == active_key), titles[0])

    @property
    def epoch_1904(self) -> bool:
        return bool(self.vm.workbook_date1904)

    @property
    def epoch(self) -> _dt.datetime:
        return CALENDAR_MAC_1904 if self.epoch_1904 else CALENDAR_WINDOWS_1900

    @epoch.setter
    def epoch(self, value: _dt.datetime) -> None:
        if value not in (CALENDAR_WINDOWS_1900, CALENDAR_MAC_1904):
            raise ValueError("epoch must be CALENDAR_WINDOWS_1900 or CALENDAR_MAC_1904")
        if value == self.epoch:
            return
        # Dates are stored as serial numbers, which would shift by four years.
        if self._loaded or any(
            _is_date_format(code)
            for title in self.sheetnames
            for code in self.vm._number_formats(sheet=title).values()
        ):
            raise ValueError("set wb.epoch on a new workbook, before writing dates")
        self.vm._set_date1904(value == CALENDAR_MAC_1904)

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
        if self._placeholder:
            self._placeholder = False
            if title is not None:
                self.active.title = title
            return self.active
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
    def defined_names(self) -> DefinedNameDict:
        """Name → :class:`DefinedName`. ``wb.defined_names["Rate"] =
        DefinedName("Rate", attr_text="Sheet1!$B$1")``, ``.add(...)`` and
        ``del`` change the workbook."""
        return DefinedNameDict(self.vm, None, dict(self.vm.defined_names()))

    @property
    def properties(self) -> DocumentProperties:
        return DocumentProperties(self)

    @property
    def security(self) -> WorkbookProtection | None:
        current = self.vm.workbook_protection()
        if current is None:
            return None
        sec = WorkbookProtection(lockStructure=current["structure"], lockWindows=current["windows"])
        sec._hash = current["password_hash"]
        sec._wb = self
        return sec

    @security.setter
    def security(self, value: WorkbookProtection | None) -> None:
        if value is None:
            self.vm.unprotect_workbook()
            return
        value._wb = self
        value._apply()

    def calculate(self) -> None:
        """Recalculate every supported formula (not available in openpyxl)."""
        self.vm.recalculate()

    def _flush_validations(self) -> None:
        for index, (ws, dv, written) in enumerate(self._validations):
            ranges = dv._ranges[written:]
            if not ranges:
                continue
            ws._vm.add_data_validation(
                " ".join(ranges), dv.type or "any", operator=dv.operator,
                formula1=dv.formula1, formula2=dv.formula2,
                allow_blank=dv.allow_blank, prompt_title=dv.promptTitle,
                prompt=dv.prompt, error_style=dv.errorStyle,
                error_title=dv.errorTitle, error=dv.error, sheet=ws.title,
            )
            self._validations[index] = (ws, dv, len(dv._ranges))

    def save(self, filename: Any) -> None:
        """Save to a path or a binary file object (such as ``io.BytesIO``)."""
        self._flush_validations()
        while self._charts:
            ws, chart = self._charts[0]
            chart._write(ws)
            del self._charts[0]
        self.vm.set_sheet(self._active_title)
        if not hasattr(filename, "write"):
            self.vm.save_workbook(str(filename))
            return
        with _tempfile.TemporaryDirectory() as directory:
            path = _os.path.join(directory, "workbook" + self._suffix)
            self.vm.save_workbook_fast(path)
            with open(path, "rb") as stream:
                filename.write(stream.read())

    def close(self) -> None:
        """No-op, for openpyxl compatibility."""

    def __repr__(self) -> str:
        return f"<Workbook sheets={self.sheetnames!r}>"


def _suffix_of(data: bytes) -> str:
    try:
        with _zipfile.ZipFile(_io.BytesIO(data)) as archive:
            names = set(archive.namelist())
    except _zipfile.BadZipFile:
        return ".xlsx"
    if "xl/vbaProject.bin" in names:
        return ".xlsm"
    if "content.xml" in names and "xl/workbook.xml" not in names:
        return ".ods"
    return ".xlsx"


def _spool(stream: Any) -> tuple[str, str]:
    """Copy a binary file object to a temporary file: ``(path, suffix)``."""
    data = stream.read()
    if not isinstance(data, (bytes, bytearray)):
        raise TypeError("the file object must be opened in binary mode")
    suffix = _suffix_of(data)
    handle, path = _tempfile.mkstemp(prefix="elixcee-", suffix=suffix)
    with _os.fdopen(handle, "wb") as out:
        out.write(data)
    return path, suffix


def _remove_quietly(path: str) -> None:
    try:
        _os.remove(path)
    except OSError:
        pass


def load_workbook(
    filename: Any,
    read_only: bool = False,
    keep_vba: bool = True,
    data_only: bool = False,
    keep_links: bool = True,
    rich_text: bool = False,
    **kwargs: Any,
) -> Workbook:
    """Open a workbook file (``.xlsx``, ``.xlsm``, ``.xls``, ``.ods``, ``.csv``, ...; openpyxl.load_workbook),
    given as a path or a binary file object such as ``io.BytesIO``.

    *read_only* and *keep_vba* are accepted for compatibility; elixcee
    always preserves the VBA project of an ``.xlsm``. ``rich_text=True``
    returns cells with per-run fonts as :class:`CellRichText` (they are kept
    on save either way). ``keep_links=False``
    rejects workbooks with external links instead of keeping them. Extra
    keyword arguments go to :func:`elixcee.load_workbook`.
    """
    kwargs.setdefault("external_links", "preserve" if keep_links else "reject")
    if not hasattr(filename, "read"):
        path = str(filename)
        try:
            vm = _native.load_workbook(path, **kwargs)
        except Exception as error:
            suffix = _os.path.splitext(path)[1].lower()
            if suffix in (".xlsx", ".xlsm", ".xltx", ".xltm") and _os.path.isfile(path) and not _zipfile.is_zipfile(path):
                raise InvalidFileException(str(error)) from error
            raise
        wb = Workbook(_vm=vm, data_only=data_only, rich_text=rich_text)
        wb._suffix = _os.path.splitext(path)[1].lower()
        wb.template = wb._suffix in (".xltx", ".xltm")
        if wb._suffix not in (".xlsx", ".xlsm", ".xltx", ".xltm", ".ods", ".ots", ".fods"):
            wb._suffix = ".xlsx"
        return wb
    path, suffix = _spool(filename)
    try:
        vm = _native.load_workbook(path, **kwargs)
        wb = Workbook(_vm=vm, data_only=data_only, rich_text=rich_text)
    except BaseException:
        _remove_quietly(path)
        raise
    wb._suffix = suffix
    # Saving copies unchanged parts from the source file, so keep it until
    # the workbook is gone.
    _weakref.finalize(wb, _remove_quietly, path)
    return wb


def _submodule(name: str, **members: Any) -> Any:
    """Register ``elixcee.openpyxl.<name>`` so ``from ... import`` works."""
    full = f"{__name__}.{name}"
    module = _types.ModuleType(full)
    module.__dict__.update(members)
    _sys.modules[full] = module
    return module


utils = _submodule(
    "utils", get_column_letter=get_column_letter,
    column_index_from_string=column_index_from_string,
    range_boundaries=range_boundaries, quote_sheetname=quote_sheetname,
    absolute_coordinate=absolute_coordinate, rows_from_range=rows_from_range,
    cols_from_range=cols_from_range, get_column_interval=get_column_interval,
    coordinate_to_tuple=coordinate_to_tuple,
)
utils.cell = _submodule(
    "utils.cell", get_column_letter=get_column_letter,
    column_index_from_string=column_index_from_string,
    range_boundaries=range_boundaries, quote_sheetname=quote_sheetname,
    absolute_coordinate=absolute_coordinate, rows_from_range=rows_from_range,
    cols_from_range=cols_from_range, get_column_interval=get_column_interval,
    coordinate_to_tuple=coordinate_to_tuple, coordinate_from_string=coordinate_from_string,
)
utils.datetime = _submodule(
    "utils.datetime", from_excel=from_excel, to_excel=to_excel,
    CALENDAR_WINDOWS_1900=CALENDAR_WINDOWS_1900, CALENDAR_MAC_1904=CALENDAR_MAC_1904,
)
utils.dataframe = _submodule("utils.dataframe", dataframe_to_rows=dataframe_to_rows)
utils.exceptions = _submodule(
    "utils.exceptions", IllegalCharacterError=IllegalCharacterError,
    InvalidFileException=InvalidFileException,
)
formula = _submodule("formula", Tokenizer=Tokenizer, Token=Token, TokenizerError=TokenizerError)
formula.tokenizer = _submodule(
    "formula.tokenizer", Tokenizer=Tokenizer, Token=Token, TokenizerError=TokenizerError
)
formula.translate = _submodule(
    "formula.translate", Translator=Translator, TranslatorError=TranslatorError
)
styles = _submodule(
    "styles", Color=Color, Font=Font, PatternFill=PatternFill, Side=Side,
    Border=Border, Alignment=Alignment, Protection=Protection,
)
formatting = _submodule("formatting")
formatting.rule = _submodule(
    "formatting.rule", CellIsRule=CellIsRule, FormulaRule=FormulaRule,
    ColorScaleRule=ColorScaleRule, DataBarRule=DataBarRule, Rule=Rule,
)
styles.differential = _submodule("styles.differential", DifferentialStyle=DifferentialStyle)
worksheet.datavalidation = _submodule("worksheet.datavalidation", DataValidation=DataValidation)
worksheet.table = _submodule("worksheet.table", Table=Table, TableStyleInfo=TableStyleInfo)
worksheet.cell_range = _submodule("worksheet.cell_range", CellRange=CellRange)
worksheet.dimensions = _submodule(
    "worksheet.dimensions", ColumnDimension=ColumnDimension, RowDimension=RowDimension
)
_sys.modules[f"{__name__}.worksheet"] = worksheet
chart = _submodule(
    "chart", Reference=Reference, Series=Series, BarChart=BarChart,
    LineChart=LineChart, AreaChart=AreaChart, PieChart=PieChart,
    DoughnutChart=DoughnutChart, ScatterChart=ScatterChart, RadarChart=RadarChart,
    BarChart3D=BarChart3D, LineChart3D=LineChart3D, AreaChart3D=AreaChart3D,
    PieChart3D=PieChart3D, ProjectedPieChart=ProjectedPieChart, BubbleChart=BubbleChart,
    SurfaceChart=SurfaceChart, StockChart=StockChart,
)
chart.series = _submodule("chart.series", Series=Series, DataPoint=DataPoint)
chart.label = _submodule("chart.label", DataLabelList=DataLabelList)
chart.marker = _submodule("chart.marker", Marker=Marker, DataPoint=DataPoint)
chart.trendline = _submodule("chart.trendline", Trendline=Trendline)
chart.axis = _submodule("chart.axis", Scaling=Scaling)
