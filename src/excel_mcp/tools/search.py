"""Find and replace tools."""

import re

from openpyxl.utils import get_column_letter

from ..app import mcp
from ..errors import ExcelMCPError
from ..ranges import parse_range, resolve_sheet
from ..session import manager

MAX_MATCHES = 500


def _compile(query: str, regex: bool, match_case: bool) -> re.Pattern:
    flags = 0 if match_case else re.IGNORECASE
    if regex:
        try:
            return re.compile(query, flags)
        except re.error as e:
            raise ExcelMCPError(f"Invalid regex '{query}': {e}") from None
    return re.compile(re.escape(query), flags)


@mcp.tool()
def find_in_workbook(
    session_id: str,
    query: str,
    sheet: str | None = None,
    regex: bool = False,
    match_case: bool = False,
) -> dict:
    """Find cells whose value contains the query text (or matches the regex).

    Searches one sheet if given, otherwise the whole workbook. Values are
    matched against their string form; formulas match on formula text.
    Returns up to 500 matches with their cell addresses.
    """
    wb = manager.get(session_id).workbook
    pattern = _compile(query, regex, match_case)
    sheets = [resolve_sheet(wb, sheet)] if sheet else wb.worksheets

    matches = []
    truncated = False
    for ws in sheets:
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is None:
                    continue
                if pattern.search(str(cell.value)):
                    matches.append({
                        "cell": f"{ws.title}!{get_column_letter(cell.column)}{cell.row}",
                        "value": str(cell.value),
                    })
                    if len(matches) >= MAX_MATCHES:
                        truncated = True
                        break
            if truncated:
                break
        if truncated:
            break

    return {"matches": matches, "count": len(matches), "truncated": truncated}


@mcp.tool()
def replace_in_range(
    session_id: str,
    range: str,
    find: str,
    replace: str,
    regex: bool = False,
    match_case: bool = False,
) -> dict:
    """Replace text in every matching cell within a range.

    Only text (string) cells are modified; numbers, dates, and formulas are
    left untouched. With regex=True, `replace` may use groups like \\1.
    """
    session = manager.get(session_id)
    rng = parse_range(session.workbook, range)
    pattern = _compile(find, regex, match_case)

    replaced = 0
    for row in rng.sheet.iter_rows(
        min_row=rng.min_row, max_row=rng.max_row,
        min_col=rng.min_col, max_col=rng.max_col,
    ):
        for cell in row:
            if not isinstance(cell.value, str) or cell.value.startswith("="):
                continue
            new_value, n = pattern.subn(replace, cell.value)
            if n:
                cell.value = new_value
                replaced += 1

    if replaced:
        session.dirty = True
    return {"range": rng.a1, "cells_changed": replaced}
