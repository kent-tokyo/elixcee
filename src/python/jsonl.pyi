from os import PathLike
from typing import Sequence
from elixcee import ReadCancellation

def xlsx_to_jsonl(
    source: str | PathLike[str], dest: str | PathLike[str], *, sheet: str,
    cell_range: str, recalculate: bool = False, date_columns: Sequence[str] = (),
    cancellation: ReadCancellation | None = None,
) -> None: ...

def jsonl_to_xlsx(
    source: str | PathLike[str], dest: str | PathLike[str], *, columns: Sequence[str],
    sheet_name: str | None = None, date_columns: Sequence[str] = (),
    cancellation: ReadCancellation | None = None,
) -> None: ...
