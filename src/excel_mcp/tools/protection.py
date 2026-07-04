"""Sheet protection: lock sheets against edits, with per-cell exceptions."""

from copy import copy

from ..app import mcp
from ..ranges import ensure_max_cells, parse_range, resolve_sheet
from ..session import manager


@mcp.tool()
def protect_sheet(
    session_id: str,
    sheet: str | None = None,
    password: str | None = None,
    allow_select_locked_cells: bool = True,
    allow_formatting: bool = False,
    allow_sorting: bool = False,
    allow_filtering: bool = False,
) -> dict:
    """Protect a sheet so locked cells cannot be edited in Excel.

    All cells are locked by default — use set_cell_locked(range, locked=false)
    BEFORE protecting to keep specific cells editable. The allow_* flags let
    users still format, sort, or filter while protected. A password (optional)
    is required to unprotect in Excel; note this is Excel's standard sheet
    protection, a deterrent rather than encryption.
    """
    session = manager.get(session_id)
    ws = resolve_sheet(session.workbook, sheet)
    p = ws.protection
    p.sheet = True
    p.selectLockedCells = not allow_select_locked_cells
    p.formatCells = p.formatColumns = p.formatRows = not allow_formatting
    p.sort = not allow_sorting
    p.autoFilter = not allow_filtering
    if password:
        p.password = password
    session.dirty = True
    return {
        "sheet": ws.title,
        "protected": True,
        "password_set": bool(password),
        "allows": {
            "select_locked_cells": allow_select_locked_cells,
            "formatting": allow_formatting,
            "sorting": allow_sorting,
            "filtering": allow_filtering,
        },
    }


@mcp.tool()
def unprotect_sheet(session_id: str, sheet: str | None = None) -> dict:
    """Remove sheet protection (no password needed here — this edits the file
    directly, unlike Excel's UI)."""
    session = manager.get(session_id)
    ws = resolve_sheet(session.workbook, sheet)
    ws.protection.sheet = False
    session.dirty = True
    return {"sheet": ws.title, "protected": False}


@mcp.tool()
def set_cell_locked(session_id: str, range: str, locked: bool) -> dict:
    """Mark cells as locked or unlocked. Takes effect only while the sheet is
    protected (protect_sheet); all cells start locked, so unlock the cells
    users should edit, then protect the sheet."""
    session = manager.get(session_id)
    rng = parse_range(session.workbook, range)
    ensure_max_cells(rng)
    for row in rng.iter_rows():
        for cell in row:
            protection = copy(cell.protection)
            protection.locked = locked
            cell.protection = protection
    session.dirty = True
    return {"range": rng.a1, "cells": rng.cell_count, "locked": locked}
