"""Row and column structure tools."""

from openpyxl.utils import column_index_from_string, get_column_letter

from ..app import mcp
from ..errors import ExcelMCPError
from ..ranges import resolve_sheet
from ..session import manager


def _col_to_index(column: str | int) -> int:
    if isinstance(column, int):
        if column < 1:
            raise ExcelMCPError(f"Column index must be >= 1, got {column}.")
        return column
    try:
        return column_index_from_string(column.upper())
    except ValueError:
        raise ExcelMCPError(
            f"Invalid column '{column}'. Use a letter like 'B' or a 1-based index."
        ) from None


@mcp.tool()
def insert_rows(session_id: str, row: int, count: int = 1, sheet: str | None = None) -> dict:
    """Insert empty rows before the given 1-based row number.

    Rows at and below `row` shift down. Note: formulas are not re-adjusted.
    """
    if row < 1 or count < 1:
        raise ExcelMCPError("row and count must be >= 1.")
    session = manager.get(session_id)
    ws = resolve_sheet(session.workbook, sheet)
    ws.insert_rows(row, count)
    session.dirty = True
    return {"inserted_rows": count, "before_row": row, "sheet": ws.title}


@mcp.tool()
def delete_rows(session_id: str, row: int, count: int = 1, sheet: str | None = None) -> dict:
    """Delete rows starting at the given 1-based row number. Rows below shift up."""
    if row < 1 or count < 1:
        raise ExcelMCPError("row and count must be >= 1.")
    session = manager.get(session_id)
    ws = resolve_sheet(session.workbook, sheet)
    ws.delete_rows(row, count)
    session.dirty = True
    return {"deleted_rows": count, "from_row": row, "sheet": ws.title}


@mcp.tool()
def insert_columns(session_id: str, column: str | int, count: int = 1, sheet: str | None = None) -> dict:
    """Insert empty columns before the given column ('B' or 1-based index).

    Columns at and right of it shift right. Note: formulas are not re-adjusted.
    """
    if count < 1:
        raise ExcelMCPError("count must be >= 1.")
    session = manager.get(session_id)
    ws = resolve_sheet(session.workbook, sheet)
    idx = _col_to_index(column)
    ws.insert_cols(idx, count)
    session.dirty = True
    return {
        "inserted_columns": count,
        "before_column": get_column_letter(idx),
        "sheet": ws.title,
    }


@mcp.tool()
def delete_columns(session_id: str, column: str | int, count: int = 1, sheet: str | None = None) -> dict:
    """Delete columns starting at the given column ('B' or 1-based index)."""
    if count < 1:
        raise ExcelMCPError("count must be >= 1.")
    session = manager.get(session_id)
    ws = resolve_sheet(session.workbook, sheet)
    idx = _col_to_index(column)
    ws.delete_cols(idx, count)
    session.dirty = True
    return {
        "deleted_columns": count,
        "from_column": get_column_letter(idx),
        "sheet": ws.title,
    }
