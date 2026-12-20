from os import PathLike
from typing import Sequence

def xlsx_to_parquet(
    source: str | PathLike[str], dest: str | PathLike[str], *, sheet: str,
    cell_range: str, schema: dict[str, str], recalculate: bool = False,
    batch_size: int = 4096,
) -> None: ...

def parquet_to_xlsx(
    source: str | PathLike[str], dest: str | PathLike[str], *, columns: Sequence[str],
    sheet_name: str | None = None, batch_size: int = 4096,
) -> None: ...
