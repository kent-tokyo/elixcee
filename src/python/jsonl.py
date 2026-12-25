"""Import flat JSON Lines records into an XLSX workbook."""

from __future__ import annotations

import json
import datetime
import decimal
import math
import os
import posixpath
import re
import tempfile
import xml.etree.ElementTree as ET
import zipfile

_native = None


def _check_cancellation(cancellation):
    if cancellation is not None and cancellation.cancelled:
        raise InterruptedError("table conversion was canceled")


def _excel_date(value, date1904, location):
    if type(value) not in (int, float) or not float(value).is_integer():
        raise ValueError(f"{location}: expected whole-day Excel date")
    serial = int(value)
    if serial < (0 if date1904 else 1) or (not date1904 and serial == 60):
        raise ValueError(f"{location}: invalid Excel date")
    if date1904:
        epoch = datetime.date(1904, 1, 1)
    else:
        epoch = datetime.date(1899, 12, 31)
        if serial > 60:
            serial -= 1
    try:
        return epoch + datetime.timedelta(days=serial)
    except OverflowError as error:
        raise ValueError(f"{location}: date out of range") from error


def _rectangle(address):
    match = re.fullmatch(r"\$?([A-Za-z]{1,3})\$?([1-9][0-9]*):\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)", address)
    if match is None:
        raise ValueError("cell_range must be a rectangular A1 range")
    def column(letters):
        number = 0
        for letter in letters.upper():
            number = number * 26 + ord(letter) - ord("A") + 1
        return number
    left, top, right, bottom = match.groups()
    first, last = column(left), column(right)
    top, bottom = int(top), int(bottom)
    if first > last or top > bottom or last > 16384 or bottom > 1048576:
        raise ValueError("cell_range is reversed or outside Excel limits")
    return left.upper(), top, right.upper(), bottom, first, last


def _formula_cache_gaps(source, sheet, recalculate, cancellation):
    """Identify formula cells that the editable workbook cannot distinguish.

    Read worksheet metadata separately because shared formula followers can
    have an empty formula element and are absent from get_range_formulas().
    """
    main = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    rel = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    package_rel = "{http://schemas.openxmlformats.org/package/2006/relationships}"
    with zipfile.ZipFile(os.fspath(source)) as archive:
        workbook = ET.fromstring(archive.read("xl/workbook.xml"))
        properties = workbook.find(f"{main}workbookPr")
        date1904 = properties is not None and properties.get("date1904", "").lower() in ("1", "true")
        sheets = workbook.findall(f"{main}sheets/{main}sheet")
        matches = [item for item in sheets if item.get("name", "").casefold() == sheet.casefold()]
        if len(matches) != 1:
            raise ValueError(f"sheet {sheet!r} was not found uniquely")
        identifier = matches[0].get(f"{rel}id")
        relationships = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        target = next((item.get("Target") for item in relationships.findall(f"{package_rel}Relationship")
                       if item.get("Id") == identifier), None)
        if not target:
            raise ValueError(f"sheet {sheet!r} has no worksheet relationship")
        part = posixpath.normpath(target.lstrip("/") if target.startswith("/") else posixpath.join("xl", target))
        if part.startswith("../") or part == "..":
            raise ValueError("invalid worksheet relationship target")
        missing = set()
        shared = set()
        errors = set()
        iso_dates = set()
        merges = []
        stream_compatible = True
        previous_cell = (0, 0)
        previous_row_cell = (0, 0)
        previous_row = 0
        has_formulas = False
        with archive.open(part) as xml:
            stack = []
            for event, element in ET.iterparse(xml, events=("start", "end")):
                if event == "start":
                    stack.append(element)
                    continue
                if element.tag == f"{main}c":
                    address = element.get("r", "").replace("$", "").upper()
                    if not address:
                        stream_compatible = False
                    if element.get("t") == "d":
                        iso_dates.add(address)
                    if address:
                        try:
                            _, cell_row, _, _, cell_col, _ = _rectangle(f"{address}:{address}")
                            if (cell_row, cell_col) <= previous_cell:
                                stream_compatible = False
                            previous_cell = (cell_row, cell_col)
                        except ValueError:
                            stream_compatible = False
                    if element.get("t") == "e":
                        errors.add(address)
                    formula = element.find(f"{main}f")
                    if formula is not None:
                        has_formulas = True
                        if formula.get("t") == "shared" and not (formula.text or ""):
                            shared.add(address)
                        value = element.find(f"{main}v")
                        if value is None or (not value.text and element.get("t") != "str"):
                            missing.add(address)
                    element.clear()
                elif element.tag == f"{main}row":
                    _check_cancellation(cancellation)
                    try:
                        current_row = int(element.get("r", ""))
                    except ValueError:
                        current_row = 0
                    if current_row <= previous_row or current_row > 1048576:
                        stream_compatible = False
                    if previous_cell != previous_row_cell and previous_cell[0] != current_row:
                        stream_compatible = False
                    previous_row = current_row
                    previous_row_cell = previous_cell
                    element.clear()
                    if len(stack) > 1:
                        stack[-2].remove(element)
                elif element.tag == f"{main}mergeCell":
                    merges.append(element.get("ref", ""))
                    element.clear()
                stack.pop()
    return missing, shared if recalculate else set(), errors, merges, date1904, stream_compatible, iso_dates, has_formulas


def _stream_workbook_rows(source, sheet, cell_range, cancellation):
    left, top, right, bottom, first, last = _rectangle(cell_range)
    _check_cancellation(cancellation)
    try:
        reader = _native.open_stream(os.fspath(source), sheet=sheet, include_row_numbers=True,
                                     cancellation=cancellation)
    except OSError:
        _check_cancellation(cancellation)
        raise
    try:
        missing, _, errors, merges, date1904, compatible, iso_dates, has_formulas = _formula_cache_gaps(source, sheet, False, cancellation)
        if has_formulas:
            reader._enable_formula_metadata()
        if reader._date1904 != date1904:
            raise ValueError("workbook date system changed while opening the worksheet")
        iso_positions = set()
        for address in iso_dates:
            _, row, _, _, col, _ = _rectangle(f"{address}:{address}")
            if top <= row <= bottom and first <= col <= last:
                iso_positions.add((row, col))
        if not compatible:
            reader.close()
            return None
        error_positions = set()
        for addresses, reason in ((missing, "formula has no cached value"), (errors, "Excel error")):
            for address in addresses:
                try:
                    _, row, _, _, col, _ = _rectangle(f"{address}:{address}")
                except ValueError:
                    raise ValueError(f"invalid cell reference {address!r}") from None
                if top <= row <= bottom and first <= col <= last:
                    error_positions.add((row, col, reason, address))
        if error_positions:
            row, col, reason, address = min(error_positions)
            raise ValueError(f"{address} (row {row}, column {col}): {reason}")
        for merged in merges:
            merge_address = merged if ":" in merged else f"{merged}:{merged}"
            _, merge_top, _, merge_bottom, merge_left, merge_right = _rectangle(merge_address)
            if first <= merge_right and merge_left <= last and top <= merge_bottom and merge_top <= bottom:
                raise ValueError(f"cell_range intersects merged range {merged}")

        def read_rows():
            expected = top
            need_metadata = has_formulas or bool(iso_positions)
            try:
                for row_number, cells in reader:
                    _check_cancellation(cancellation)
                    metadata = reader._row_metadata if need_metadata else ()
                    if row_number < top:
                        continue
                    while expected < min(row_number, bottom + 1):
                        _check_cancellation(cancellation)
                        yield [None] * (last - first + 1)
                        expected += 1
                    if row_number > bottom:
                        continue
                    values = cells[first - 1:last]
                    values.extend([None] * (last - first + 1 - len(values)))
                    for index, value in enumerate(values, first):
                        location = f"row {row_number}, column {index}"
                        iso_date, error, formula, cached = (
                            metadata[index - 1] if index <= len(metadata) else (False, False, False, False)
                        )
                        if formula and not cached:
                            raise ValueError(f"{location}: formula has no cached value")
                        if error:
                            raise ValueError(f"{location}: Excel error {value}")
                        if iso_date or (row_number, index) in iso_positions:
                            if not isinstance(value, str):
                                raise ValueError(f"{location}: invalid ISO date cell")
                            try:
                                parsed = datetime.datetime.fromisoformat(value.replace("Z", "+00:00"))
                            except ValueError as error:
                                raise ValueError(f"{location}: invalid ISO date cell") from error
                            if parsed.tzinfo is not None or parsed.time() != datetime.time():
                                raise ValueError(f"{location}: ISO date contains a time or timezone")
                            date = parsed.date()
                            epoch = datetime.date(1904, 1, 1) if date1904 else datetime.date(1899, 12, 31)
                            serial = (date - epoch).days
                            if date1904 and serial < 0 or not date1904 and serial < 1:
                                raise ValueError(f"{location}: date precedes Excel epoch")
                            if not date1904 and date >= datetime.date(1900, 3, 1):
                                serial += 1
                            values[index - first] = serial
                        if isinstance(value, _native.ExcelError):
                            raise ValueError(f"{location}: Excel error {value}")
                        if isinstance(value, float) and not math.isfinite(value):
                            raise ValueError(f"{location}: non-finite number")
                        if type(value) is int and abs(value) > 2**53:
                            raise ValueError(f"{location}: integer exceeds exact Excel precision")
                    yield values
                    expected = row_number + 1
                if reader.termination_reason != "eof":
                    raise IOError(f"worksheet read stopped: {reader.termination_reason}")
                while expected <= bottom:
                    _check_cancellation(cancellation)
                    yield [None] * (last - first + 1)
                    expected += 1
            finally:
                reader.close()

        rows = read_rows()
        headers = next(rows)
        if any(not isinstance(name, str) or not name for name in headers) or len(set(headers)) != len(headers):
            rows.close()
            raise ValueError("header names must be unique non-empty strings")
        return headers, rows, date1904, top
    except BaseException:
        reader.close()
        raise


def _workbook_rows(source, sheet, cell_range, recalculate, cancellation=None):
    if not recalculate:
        streamed = _stream_workbook_rows(source, sheet, cell_range, cancellation)
        if streamed is not None:
            return streamed
    left, top, right, bottom, first, last = _rectangle(cell_range)
    _check_cancellation(cancellation)
    try:
        workbook = _native.load_workbook(os.fspath(source), sheet=sheet, cancellation=cancellation)
    except OSError:
        _check_cancellation(cancellation)
        raise
    missing_cache, unrecalculable, _, _, _, _, iso_dates, _ = _formula_cache_gaps(source, sheet, recalculate, cancellation)
    for address in iso_dates:
        _, row, _, _, col, _ = _rectangle(f"{address}:{address}")
        if top <= row <= bottom and first <= col <= last:
            raise ValueError(f"{address}: ISO date cells are not supported")
    for address in missing_cache if not recalculate else unrecalculable:
        try:
            _, row, _, _, col, _ = _rectangle(f"{address}:{address}")
        except ValueError:
            raise ValueError(f"invalid formula cell reference {address!r}") from None
        if top <= row <= bottom and first <= col <= last:
            reason = "shared formula cannot be recalculated" if recalculate else "formula has no cached value"
            raise ValueError(f"{address}: {reason}")
    for merged in workbook.merged_cells(sheet):
        merge_address = merged if ":" in merged else f"{merged}:{merged}"
        _, merge_top, _, merge_bottom, merge_left, merge_right = _rectangle(merge_address)
        if first <= merge_right and merge_left <= last and top <= merge_bottom and merge_top <= bottom:
            raise ValueError(f"cell_range intersects merged range {merged}")
    if recalculate:
        workbook.set_cancellation(cancellation)
        try:
            workbook.recalculate()
        except RuntimeError:
            _check_cancellation(cancellation)
            raise
        _check_cancellation(cancellation)
    opaque_errors = set(workbook._opaque_error_cells(sheet))
    def validate_row(row, values, formulas):
        for index, (value, formula) in enumerate(zip(values, formulas), first):
            location = f"row {row}, column {index}"
            if (row, index) in opaque_errors:
                raise ValueError(f"{location}: Excel error {value}")
            if formula is not None and value is None:
                raise ValueError(f"{location}: formula has no cached value")
            if isinstance(value, _native.ExcelError):
                raise ValueError(f"{location}: Excel error {value}")
            if isinstance(value, float) and not math.isfinite(value):
                raise ValueError(f"{location}: non-finite number")
            if type(value) is int and abs(value) > 2**53:
                raise ValueError(f"{location}: integer exceeds exact Excel precision")
            if value is not None and not isinstance(value, (str, bool, int, float)):
                raise ValueError(f"{location}: unsupported cell value")
        return values
    def read_rows(start, end):
        for batch_start in range(start, end + 1, 512):
            _check_cancellation(cancellation)
            batch_end = min(batch_start + 511, end)
            address = f"{left}{batch_start}:{right}{batch_end}"
            values = workbook.get_range(address, sheet=sheet)
            formulas = workbook.get_range_formulas(address, sheet=sheet)
            for row, row_values, row_formulas in zip(range(batch_start, batch_end + 1), values, formulas):
                yield validate_row(row, row_values, row_formulas)
    headers = next(read_rows(top, top))
    if any(not isinstance(name, str) or not name for name in headers) or len(set(headers)) != len(headers):
        raise ValueError("header names must be unique non-empty strings")
    return headers, read_rows(top + 1, bottom), workbook.workbook_date1904, top


def xlsx_to_jsonl(source, dest, *, sheet, cell_range, recalculate=False, date_columns=(), cancellation=None):
    """Export a rectangular worksheet range as UTF-8 JSON Lines.

    The first row supplies unique column names. Formula cells use cached values
    unless recalculate is true. A missing cache or Excel error stops export.
    """
    headers, rows, date1904, top = _workbook_rows(source, sheet, cell_range, recalculate, cancellation)
    temporary = None
    try:
        date_columns = set(date_columns)
        if not date_columns.issubset(headers):
            raise ValueError("date_columns must name columns in the header")
        destination = os.path.abspath(os.fspath(dest))
        descriptor, temporary = tempfile.mkstemp(prefix=".elixcee-", suffix=".jsonl", dir=os.path.dirname(destination))
        with os.fdopen(descriptor, "w", encoding="utf-8", newline="\n") as output:
            for row_number, row in enumerate(rows, top + 1):
                _check_cancellation(cancellation)
                record = dict(zip(headers, row))
                for name in date_columns:
                    if record[name] is not None:
                        record[name] = _excel_date(record[name], date1904, f"row {row_number}, column {name!r}").isoformat()
                output.write(json.dumps(record, ensure_ascii=False, allow_nan=False) + "\n")
        _check_cancellation(cancellation)
        os.replace(temporary, destination)
    finally:
        rows.close()
        if temporary is not None and os.path.exists(temporary):
            os.unlink(temporary)


def _object(pairs):
    result = {}
    for key, value in pairs:
        if key in result:
            raise ValueError(f"duplicate key {key!r}")
        result[key] = value
    return result


def _invalid_number(value):
    raise ValueError(f"invalid number {value}")


def _json_float(value):
    result = float(value)
    if not math.isfinite(result):
        raise ValueError(f"number out of range: {value}")
    if result == 0.0:
        try:
            nonzero = decimal.Decimal(value) != 0
        except decimal.InvalidOperation as error:
            raise ValueError(f"invalid number: {value}") from error
        if nonzero:
            raise ValueError(f"number underflows to zero: {value}")
    elif not _holds(result, value):
        raise ValueError(f"number exceeds exact Excel precision: {value}")
    return result


def _holds(result, text):
    """Whether the float says what ``text`` says: as its shortest form, or
    rounded to as many digits as were written ("0.10000000000000001")."""
    written = decimal.Decimal(text)
    if decimal.Decimal(repr(result)) == written:
        return True
    digits = len("".join(map(str, written.as_tuple().digits)).rstrip("0"))
    return decimal.Decimal(format(result, f".{digits}g")) == written


def jsonl_to_xlsx(source, dest, *, columns, sheet_name=None, date_columns=(), cancellation=None):
    """Write flat JSON objects to a new XLSX file, preserving column order.

    Missing keys produce empty cells. Invalid records abort the output, leaving
    any existing destination untouched. The first worksheet row is the header.
    """
    columns = list(columns)
    if not columns or len(columns) > 16384:
        raise ValueError("columns must contain between 1 and 16384 names")
    if any(not isinstance(name, str) or not name for name in columns):
        raise ValueError("column names must be non-empty strings")
    if len(set(columns)) != len(columns):
        raise ValueError("column names must be unique")
    allowed = set(columns)
    _check_cancellation(cancellation)
    date_columns = set(date_columns)
    if not date_columns.issubset(allowed):
        raise ValueError("date_columns must name columns in columns")
    with _native.create_stream_bounded(os.fspath(dest), sheet_name=sheet_name) as writer:
        with open(os.fspath(source), encoding="utf-8") as input_file:
            writer.append(columns)
            for line_number, line in enumerate(input_file, 1):
                _check_cancellation(cancellation)
                try:
                    record = json.loads(line, object_pairs_hook=_object,
                                        parse_constant=_invalid_number,
                                        parse_float=_json_float)
                    _check_cancellation(cancellation)
                    if not isinstance(record, dict):
                        raise ValueError("expected a JSON object")
                    unknown = record.keys() - allowed
                    if unknown:
                        raise ValueError(f"unexpected keys: {sorted(unknown)!r}")
                    row = []
                    for column in columns:
                        value = record.get(column)
                        if isinstance(value, (dict, list)):
                            raise ValueError(f"nested value in {column!r}")
                        if type(value) is int and abs(value) > 2**53:
                            raise ValueError(f"integer in {column!r} exceeds exact Excel precision")
                        if isinstance(value, float) and not math.isfinite(value):
                            raise ValueError(f"non-finite number in {column!r}")
                        if column in date_columns and value is not None:
                            if not isinstance(value, str):
                                raise ValueError(f"date in {column!r} must be an ISO date string")
                            value = datetime.date.fromisoformat(value)
                            if value.isoformat() != record[column] or value < datetime.date(1900, 1, 1):
                                raise ValueError(f"date in {column!r} must be an ISO date from 1900 onward")
                        row.append(value)
                    writer.append(row)
                except (ValueError, TypeError, OverflowError) as error:
                    raise ValueError(f"line {line_number}: {error}") from error
            _check_cancellation(cancellation)
