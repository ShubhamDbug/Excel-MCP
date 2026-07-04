"""CSV and JSON import/export."""

import csv
import json

from ..app import mcp
from ..errors import ExcelMCPError, InvalidPathError
from ..ranges import MAX_CELLS_PER_OP, ensure_max_cells, parse_range, parse_single_cell, resolve_sheet
from ..session import manager, validate_file_path
from .data import _to_json_value

CSV_SUFFIXES = {".csv", ".txt"}
JSON_SUFFIXES = {".json"}

# exports write to disk (no token limits), so allow bigger ranges than edits
MAX_CELLS_PER_EXPORT = 1_000_000


def _detect(text: str):
    """Convert a CSV field to int/float when it looks numeric; '' becomes None."""
    if text == "":
        return None
    try:
        return int(text)
    except ValueError:
        pass
    try:
        return float(text)
    except ValueError:
        return text


def _export_target(raw_path: str, suffixes: set[str], overwrite: bool):
    path = validate_file_path(raw_path, suffixes, must_exist=False)
    if path.exists() and not overwrite:
        raise InvalidPathError(
            f"File already exists: {path}. Pass overwrite=True to replace it."
        )
    return path


def _export_range(session_id: str, range: str | None, sheet: str | None):
    """Resolve the range (or the sheet's used range) for an export."""
    wb = manager.get(session_id).workbook
    if range is not None:
        rng = parse_range(wb, range, default_sheet=sheet)
    else:
        ws = resolve_sheet(wb, sheet)
        rng = parse_range(wb, f"'{ws.title}'!{ws.dimensions}")
    ensure_max_cells(rng, cap=MAX_CELLS_PER_EXPORT)
    return rng


@mcp.tool()
def import_csv(
    session_id: str,
    csv_path: str,
    start_cell: str = "A1",
    sheet: str | None = None,
    delimiter: str = ",",
    encoding: str = "utf-8-sig",
    detect_types: bool = True,
) -> dict:
    """Import a CSV file into a sheet, starting at start_cell.

    With detect_types=true (default), numeric fields become numbers and empty
    fields become empty cells; otherwise everything is written as text.
    Existing cells in the target area are overwritten.
    """
    path = validate_file_path(csv_path, CSV_SUFFIXES, must_exist=True)
    session = manager.get(session_id)
    rng = parse_single_cell(session.workbook, start_cell, default_sheet=sheet)

    try:
        with open(path, newline="", encoding=encoding) as f:
            rows = list(csv.reader(f, delimiter=delimiter))
    except (UnicodeDecodeError, csv.Error) as e:
        raise ExcelMCPError(
            f"Could not parse '{path}' as CSV ({e}). "
            "Check the encoding and delimiter parameters."
        ) from None
    if not rows:
        raise ExcelMCPError(f"'{path}' is empty; nothing to import.")

    n_cols = max(len(r) for r in rows)
    if len(rows) * n_cols > MAX_CELLS_PER_OP:
        raise ExcelMCPError(
            f"CSV has {len(rows) * n_cols:,} cells, above the "
            f"{MAX_CELLS_PER_OP:,}-cell import limit. Split the file."
        )

    ws = rng.sheet
    for r_off, row in enumerate(rows):
        for c_off, field in enumerate(row):
            value = _detect(field) if detect_types else (field or None)
            ws.cell(row=rng.min_row + r_off, column=rng.min_col + c_off).value = value
    session.dirty = True
    return {
        "imported_rows": len(rows),
        "columns": n_cols,
        "into": rng.a1,
        "sheet": ws.title,
    }


@mcp.tool()
def export_csv(
    session_id: str,
    csv_path: str,
    range: str | None = None,
    sheet: str | None = None,
    delimiter: str = ",",
    overwrite: bool = False,
) -> dict:
    """Export a range (or a sheet's whole used range) to a CSV file.

    Formula cells export their formula text; run recalculate_workbook and
    read from read_calculated_range if you need computed values instead.
    Dates become ISO strings, empty cells become empty fields.
    """
    path = _export_target(csv_path, CSV_SUFFIXES, overwrite)
    rng = _export_range(session_id, range, sheet)
    rows = 0
    with open(path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f, delimiter=delimiter)
        for row in rng.iter_rows():
            writer.writerow([
                "" if c.value is None else _to_json_value(c.value) for c in row
            ])
            rows += 1
    return {"exported": str(path), "range": rng.a1, "rows": rows}


@mcp.tool()
def export_json(
    session_id: str,
    json_path: str,
    range: str | None = None,
    sheet: str | None = None,
    first_row_is_header: bool = True,
    overwrite: bool = False,
) -> dict:
    """Export a range (or a sheet's whole used range) to a JSON file.

    With first_row_is_header=true (default) the output is a list of objects
    keyed by the header row; otherwise a list of row arrays.
    """
    path = _export_target(json_path, JSON_SUFFIXES, overwrite)
    rng = _export_range(session_id, range, sheet)
    values = [[_to_json_value(c.value) for c in row] for row in rng.iter_rows()]

    if first_row_is_header:
        if not values:
            raise ExcelMCPError("Range is empty; nothing to export.")
        header = [
            str(h) if h is not None else f"column_{i + 1}"
            for i, h in enumerate(values[0])
        ]
        payload = [dict(zip(header, row)) for row in values[1:]]
    else:
        payload = values

    with open(path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2, default=str)
    return {"exported": str(path), "range": rng.a1, "records": len(payload)}
