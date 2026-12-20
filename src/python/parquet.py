"""Exchange tabular data between Parquet files and XLSX workbooks."""

from __future__ import annotations

import datetime
import contextlib
import math
import os
import tempfile

from elixcee.jsonl import _check_cancellation, _excel_date, _workbook_rows

_native = None


def _arrow():
    try:
        import pyarrow as pa
        import pyarrow.parquet as parquet
    except ImportError as error:
        raise ImportError("Parquet support requires pyarrow; install elixcee[parquet]") from error
    return pa, parquet


def xlsx_to_parquet(source, dest, *, sheet, cell_range, schema, recalculate=False,
                    batch_size=4096, cancellation=None):
    """Write a worksheet range to Parquet using explicit column types.

    Supported type names are string, bool, int64, float64 and date. The first
    row of the range must match the schema keys in the same order.
    """
    pa, parquet = _arrow()
    if not isinstance(batch_size, int) or isinstance(batch_size, bool) or batch_size <= 0:
        raise ValueError("batch_size must be a positive integer")
    types = {"string": pa.string(), "bool": pa.bool_(), "int64": pa.int64(),
             "float64": pa.float64(), "date": pa.date32()}
    if not isinstance(schema, dict) or not schema:
        raise ValueError("schema must be a non-empty mapping of column names to types")
    if any(kind not in types for kind in schema.values()):
        raise ValueError("unsupported schema type")
    headers, rows, date1904, top = _workbook_rows(source, sheet, cell_range, recalculate, cancellation)
    temporary = None
    try:
        if headers != list(schema):
            raise ValueError("schema column names and order must match the worksheet header")
        arrow_schema = pa.schema([(name, types[kind]) for name, kind in schema.items()])
        destination = os.path.abspath(os.fspath(dest))
        descriptor, temporary = tempfile.mkstemp(prefix=".elixcee-", suffix=".parquet", dir=os.path.dirname(destination))
        os.close(descriptor)
        with parquet.ParquetWriter(temporary, arrow_schema) as writer:
            batch = [[] for _ in headers]
            for row_number, row in enumerate(rows, top + 1):
                _check_cancellation(cancellation)
                for index, (name, value) in enumerate(zip(headers, row)):
                    kind = schema[name]
                    location = f"row {row_number}, column {name!r}"
                    if value is not None:
                        if kind == "string" and not isinstance(value, str):
                            raise ValueError(f"{location}: expected string")
                        if kind == "bool" and type(value) is not bool:
                            raise ValueError(f"{location}: expected boolean")
                        if kind == "int64":
                            if type(value) is float and value.is_integer():
                                if abs(value) > 2**53:
                                    raise ValueError(f"{location}: integer exceeds exact Excel precision")
                                value = int(value)
                            if type(value) is not int:
                                raise ValueError(f"{location}: expected integer")
                        if kind == "float64":
                            if type(value) not in (int, float):
                                raise ValueError(f"{location}: expected number")
                            value = float(value)
                        if kind == "date":
                            value = _excel_date(value, date1904, location)
                    batch[index].append(value)
                if len(batch[0]) == batch_size:
                    writer.write_table(pa.Table.from_arrays(batch, schema=arrow_schema))
                    batch = [[] for _ in headers]
            if batch[0]:
                writer.write_table(pa.Table.from_arrays(batch, schema=arrow_schema))
        _check_cancellation(cancellation)
        os.replace(temporary, destination)
    finally:
        rows.close()
        if temporary is not None and os.path.exists(temporary):
            os.unlink(temporary)


def parquet_to_xlsx(source, dest, *, columns, sheet_name=None, batch_size=4096, cancellation=None):
    """Create an XLSX workbook from selected Parquet columns in the given order.

    Scalar booleans, integers, floats, UTF-8 strings, dates and timezone-free
    timestamps are accepted. Inputs that cannot be represented safely in an
    Excel cell cause an exception and leave an existing destination untouched.
    """
    pa, parquet = _arrow()
    _check_cancellation(cancellation)
    columns = list(columns)
    if not columns or len(columns) > 16384:
        raise ValueError("columns must contain between 1 and 16384 names")
    if any(not isinstance(name, str) or not name for name in columns):
        raise ValueError("column names must be non-empty strings")
    if len(set(columns)) != len(columns):
        raise ValueError("column names must be unique")
    if not isinstance(batch_size, int) or isinstance(batch_size, bool) or batch_size <= 0:
        raise ValueError("batch_size must be a positive integer")
    with contextlib.ExitStack() as resources:
        parquet_file = resources.enter_context(parquet.ParquetFile(os.fspath(source)))
        schema = parquet_file.schema_arrow
        number_formats = []
        for name in columns:
            indices = schema.get_all_field_indices(name)
            if len(indices) != 1:
                raise ValueError(f"column {name!r} must occur exactly once in the Parquet schema")
            data_type = schema.field(indices[0]).type
            supported = (pa.types.is_boolean(data_type) or pa.types.is_integer(data_type)
                         or pa.types.is_floating(data_type) or pa.types.is_string(data_type)
                         or pa.types.is_large_string(data_type) or pa.types.is_date(data_type)
                         or pa.types.is_timestamp(data_type))
            if not supported:
                raise ValueError(f"unsupported type {data_type} for column {name!r}")
            if pa.types.is_timestamp(data_type) and (data_type.tz is not None or data_type.unit == "ns"):
                raise ValueError(f"unsupported timestamp {data_type} for column {name!r}")
            number_formats.append("yyyy-mm-dd hh:mm:ss.000" if pa.types.is_timestamp(data_type) else None)
        if parquet_file.metadata.num_rows > 1048575:
            raise ValueError("input exceeds the Excel row limit including the header")
        with _native.create_stream_bounded(
            os.fspath(dest), sheet_name=sheet_name, number_formats=number_formats
        ) as writer:
            writer.append(columns)
            row_number = 1
            for batch in parquet_file.iter_batches(batch_size=batch_size, columns=columns):
                _check_cancellation(cancellation)
                arrays = [batch.column(batch.schema.get_field_index(name)) for name in columns]
                for values in zip(*(array.to_pylist() for array in arrays)):
                    _check_cancellation(cancellation)
                    row_number += 1
                    for name, value in zip(columns, values):
                        if type(value) is int and abs(value) > 2**53:
                            raise ValueError(f"row {row_number}, column {name!r}: integer exceeds exact Excel precision")
                        if isinstance(value, float) and not math.isfinite(value):
                            raise ValueError(f"row {row_number}, column {name!r}: non-finite number")
                        if isinstance(value, (datetime.date, datetime.datetime)) and value.year < 1900:
                            raise ValueError(f"row {row_number}, column {name!r}: date precedes Excel epoch")
                        if isinstance(value, datetime.datetime) and value.microsecond % 1000:
                            raise ValueError(f"row {row_number}, column {name!r}: sub-millisecond timestamp cannot be preserved")
                    writer.append(values)
            _check_cancellation(cancellation)
            parquet_file.close()
