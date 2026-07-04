"""Cell and range data tools: the core read/write surface."""

from datetime import date, datetime, time

from openpyxl.utils import get_column_letter

from ..app import mcp
from ..errors import ExcelMCPError
from ..ranges import parse_range, parse_single_cell, resolve_sheet
from ..session import manager

MAX_CELLS_PER_READ = 10_000


def _to_json_value(value):
    """Convert an openpyxl cell value to a JSON-safe type."""
    if isinstance(value, (datetime, date, time)):
        return value.isoformat()
    return value


def _read_values(rng) -> list[list]:
    ws = rng.sheet
    return [
        [_to_json_value(cell.value) for cell in row]
        for row in ws.iter_rows(
            min_row=rng.min_row,
            max_row=rng.max_row,
            min_col=rng.min_col,
            max_col=rng.max_col,
        )
    ]


@mcp.tool()
def read_cell(session_id: str, cell: str) -> dict:
    """Read one cell's value. cell is A1 notation, e.g. 'B2' or 'Sheet1!B2'.

    Returns the stored value; for formula cells this is the formula text
    (e.g. '=SUM(A1:A5)'), since files edited outside Excel hold no cached result.
    """
    wb = manager.get(session_id).workbook
    rng = parse_single_cell(wb, cell)
    c = rng.sheet.cell(row=rng.min_row, column=rng.min_col)
    return {"range": rng.a1, "value": _to_json_value(c.value)}


@mcp.tool()
def write_cell(session_id: str, cell: str, value: str | int | float | bool | None) -> dict:
    """Write a value to one cell. Strings starting with '=' are stored as formulas.

    Pass null to clear the cell. Dates should be ISO strings; they are stored
    as text unless the cell already has a date number format.
    """
    session = manager.get(session_id)
    rng = parse_single_cell(session.workbook, cell)
    # assign .value directly: ws.cell(value=None) would silently skip clearing
    rng.sheet.cell(row=rng.min_row, column=rng.min_col).value = value
    session.dirty = True
    return {"written": rng.a1, "value": value}


@mcp.tool()
def read_range(session_id: str, range: str) -> dict:
    """Read a rectangular range as a 2D array (rows of cell values).

    Large ranges are truncated at 10,000 cells; the response then includes
    truncated=true and next_range to continue reading from.
    """
    wb = manager.get(session_id).workbook
    rng = parse_range(wb, range)

    truncated = False
    next_range = None
    max_row = rng.max_row
    n_cols = rng.max_col - rng.min_col + 1
    if rng.cell_count > MAX_CELLS_PER_READ:
        rows_allowed = max(1, MAX_CELLS_PER_READ // n_cols)
        max_row = rng.min_row + rows_allowed - 1
        truncated = True
        next_range = (
            f"{rng.sheet.title}!{get_column_letter(rng.min_col)}{max_row + 1}"
            f":{get_column_letter(rng.max_col)}{rng.max_row}"
        )
        rng.max_row = max_row

    result = {"range": rng.a1, "values": _read_values(rng), "truncated": truncated}
    if next_range:
        result["next_range"] = next_range
    return result


@mcp.tool()
def write_range(session_id: str, start_cell: str, values: list[list]) -> dict:
    """Write a 2D array of values starting at start_cell (top-left corner).

    values is a list of rows, e.g. [["Name","Age"],["Ana",31]]. Strings starting
    with '=' are stored as formulas. null leaves a gap (clears that cell).
    """
    if not values or not any(len(r) for r in values):
        raise ExcelMCPError("values must be a non-empty 2D array (list of rows).")
    session = manager.get(session_id)
    rng = parse_single_cell(session.workbook, start_cell)
    ws = rng.sheet
    for r_off, row in enumerate(values):
        for c_off, value in enumerate(row):
            ws.cell(row=rng.min_row + r_off, column=rng.min_col + c_off).value = value
    session.dirty = True
    n_rows = len(values)
    n_cols = max(len(r) for r in values)
    end = f"{get_column_letter(rng.min_col + n_cols - 1)}{rng.min_row + n_rows - 1}"
    return {
        "written": f"{ws.title}!{get_column_letter(rng.min_col)}{rng.min_row}:{end}",
        "rows": n_rows,
        "columns": n_cols,
    }


@mcp.tool()
def read_sheet(session_id: str, sheet: str | None = None, first_row_is_header: bool = False) -> dict:
    """Read a whole sheet's used range. Omit sheet to read the active sheet.

    With first_row_is_header=true, returns records as a list of dicts keyed by
    the header row. Truncates at 10,000 cells like read_range.
    """
    wb = manager.get(session_id).workbook
    ws = resolve_sheet(wb, sheet)
    if ws.max_row == 1 and ws.max_column == 1 and ws.cell(1, 1).value is None:
        return {"range": f"{ws.title}!A1", "values": [], "truncated": False}

    result = read_range(session_id, f"'{ws.title}'!{ws.dimensions}")
    if first_row_is_header and result["values"]:
        header = [str(h) if h is not None else f"column_{i+1}"
                  for i, h in enumerate(result["values"][0])]
        result["records"] = [dict(zip(header, row)) for row in result["values"][1:]]
        del result["values"]
    return result


@mcp.tool()
def append_rows(session_id: str, values: list[list], sheet: str | None = None) -> dict:
    """Append rows after the last used row of a sheet (like adding to a table).

    values is a list of rows. Omit sheet to use the active sheet.
    """
    if not values:
        raise ExcelMCPError("values must be a non-empty list of rows.")
    session = manager.get(session_id)
    ws = resolve_sheet(session.workbook, sheet)
    # write explicitly rather than ws.append(): openpyxl's append cursor sits
    # at row 1 on loaded-but-empty sheets, which would skip the first row
    sheet_is_empty = ws.max_row == 1 and ws.max_column == 1 and ws.cell(1, 1).value is None
    first_new_row = 1 if sheet_is_empty else ws.max_row + 1
    for r_off, row in enumerate(values):
        for c_off, value in enumerate(row):
            ws.cell(row=first_new_row + r_off, column=1 + c_off).value = value
    session.dirty = True
    return {
        "appended_rows": len(values),
        "first_row": first_new_row,
        "sheet": ws.title,
    }


@mcp.tool()
def clear_range(session_id: str, range: str) -> dict:
    """Clear values (not formatting) from every cell in a range."""
    session = manager.get(session_id)
    rng = parse_range(session.workbook, range)
    for row in rng.sheet.iter_rows(
        min_row=rng.min_row, max_row=rng.max_row,
        min_col=rng.min_col, max_col=rng.max_col,
    ):
        for cell in row:
            cell.value = None
    session.dirty = True
    return {"cleared": rng.a1, "cells": rng.cell_count}


@mcp.tool()
def get_used_range(session_id: str, sheet: str | None = None) -> dict:
    """Get the bounding range of used cells on a sheet, e.g. 'A1:F120'."""
    wb = manager.get(session_id).workbook
    ws = resolve_sheet(wb, sheet)
    return {
        "sheet": ws.title,
        "used_range": ws.dimensions,
        "rows": ws.max_row,
        "columns": ws.max_column,
    }
