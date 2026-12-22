"""Edit an already open Microsoft Excel workbook, with per-range undo/redo."""

from contextlib import contextmanager
from datetime import date, datetime, time
from pathlib import Path
from uuid import uuid4
import re

from ..app import mcp
from ..errors import ExcelMCPError
from ..session import validate_file_path
from .calc import _com_modules

_connections: dict[str, Path] = {}
_undo: dict[str, list[tuple[str, str, object, object]]] = {}
_redo: dict[str, list[tuple[str, str, object, object]]] = {}
_LIMIT = 20


def _jsonify(value):
    if isinstance(value, (tuple, list)):
        return [_jsonify(item) for item in value]
    if isinstance(value, (date, datetime, time)):
        return value.isoformat()
    return value


@contextmanager
def _attached(path: Path):
    pythoncom, client = _com_modules()
    pythoncom.CoInitialize()
    try:
        try:
            excel = client.GetActiveObject("Excel.Application")
        except Exception:
            raise ExcelMCPError("Excel is not running. Open the workbook in desktop Excel first.") from None
        for workbook in excel.Workbooks:
            if Path(str(workbook.FullName)).resolve() == path:
                yield workbook
                return
        raise ExcelMCPError(f"Workbook is not open in the active Excel instance: {path}")
    finally:
        pythoncom.CoUninitialize()


def _connection(connection_id: str) -> Path:
    try:
        return _connections[connection_id]
    except KeyError:
        raise ExcelMCPError("Unknown live connection. Call live_connect with an open workbook path.") from None


def _range(workbook, sheet: str, address: str):
    if not re.fullmatch(r"\$?[A-Za-z]{1,3}\$?[1-9]\d{0,6}(:\$?[A-Za-z]{1,3}\$?[1-9]\d{0,6})?", address):
        raise ExcelMCPError("Use one unqualified A1 rectangle, for example A1:B3.")
    try:
        return workbook.Worksheets(sheet).Range(address)
    except Exception:
        raise ExcelMCPError(f"Invalid sheet or range: {sheet}!{address}") from None


@mcp.tool()
def live_connect(path: str) -> dict:
    """Connect to a workbook already open in desktop Excel on Windows. Use its absolute .xlsx/.xlsm path. Returns connection_id for live tools."""
    target = validate_file_path(path, {".xlsx", ".xlsm"}, must_exist=True).resolve()
    with _attached(target) as workbook:
        sheets = [ws.Name for ws in workbook.Worksheets]
    connection_id = uuid4().hex[:12]
    _connections[connection_id] = target
    _undo[connection_id], _redo[connection_id] = [], []
    return {"connection_id": connection_id, "path": str(target), "sheets": sheets}


@mcp.tool()
def live_read_range(connection_id: str, sheet: str, range: str) -> dict:
    """Read current values and formulas in desktop Excel. A single cell returns scalars and a rectangle returns rows. Values are not formatted display strings."""
    with _attached(_connection(connection_id)) as workbook:
        cells = _range(workbook, sheet, range)
        if cells.CountLarge > 10000:
            raise ExcelMCPError("Read range exceeds 10,000 cells. Use a smaller range.")
        values, formulas = cells.Value, cells.Formula
    return {"sheet": sheet, "range": range, "values": _jsonify(values), "formulas": _jsonify(formulas)}


@mcp.tool()
def live_write_range(connection_id: str, sheet: str, range: str, values: list[list]) -> dict:
    """Write a rectangular 2D array directly to an open Excel workbook. Dimensions must exactly match range. Formula strings start with '='. Use live_undo to revert."""
    if not values or not values[0] or any(len(row) != len(values[0]) for row in values):
        raise ExcelMCPError("values must be a nonempty rectangular 2D array.")
    with _attached(_connection(connection_id)) as workbook:
        cells = _range(workbook, sheet, range)
        if cells.Rows.Count != len(values) or cells.Columns.Count != len(values[0]):
            raise ExcelMCPError(f"Range is {cells.Rows.Count} rows by {cells.Columns.Count} columns; values are {len(values)} by {len(values[0])}.")
        if cells.CountLarge > 10000:
            raise ExcelMCPError("Write range exceeds 10,000 cells. Use a smaller range.")
        before = cells.Formula
        after = values[0][0] if cells.CountLarge == 1 else tuple(tuple(row) for row in values)
        try:
            cells.Formula = after
            # Excel normalizes formula strings and numeric constants on write.
            after = cells.Formula
        except Exception as exc:
            cells.Formula = before
            raise ExcelMCPError(f"Excel rejected the write and the previous values were restored: {exc}") from None
    entry = (sheet, range, before, after)
    _undo[connection_id].append(entry)
    del _undo[connection_id][:-_LIMIT]
    _redo[connection_id].clear()
    return {"written": f"{sheet}!{range}", "cells": len(values) * len(values[0]), "undo_available": len(_undo[connection_id])}


def _step(connection_id: str, backwards: bool) -> dict:
    source = _undo if backwards else _redo
    destination = _redo if backwards else _undo
    _connection(connection_id)
    if not source[connection_id]:
        raise ExcelMCPError("No live change available to undo." if backwards else "No live change available to redo.")
    sheet, address, before, after = source[connection_id][-1]
    with _attached(_connection(connection_id)) as workbook:
        cells = _range(workbook, sheet, address)
        expected = after if backwards else before
        if cells.Formula != expected:
            raise ExcelMCPError("Cells changed since this edit. Undo stopped to avoid overwriting someone else's changes.")
        cells.Formula = before if backwards else after
    source[connection_id].pop()
    destination[connection_id].append((sheet, address, before, after))
    return {"restored": f"{sheet}!{address}", "undo_available": len(_undo[connection_id]), "redo_available": len(_redo[connection_id])}


@mcp.tool()
def live_undo(connection_id: str) -> dict:
    """Revert the last live_write_range edit, if those cells have not changed since."""
    return _step(connection_id, True)


@mcp.tool()
def live_redo(connection_id: str) -> dict:
    """Reapply the last undone live edit, if those cells have not changed since."""
    return _step(connection_id, False)


@mcp.tool()
def live_status(connection_id: str) -> dict:
    """Check that the Excel workbook is still open and show available live undo/redo steps."""
    path = _connection(connection_id)
    with _attached(path) as workbook:
        return {"path": str(path), "workbook": workbook.Name,
                "undo_available": len(_undo[connection_id]), "redo_available": len(_redo[connection_id])}


@mcp.tool()
def live_disconnect(connection_id: str) -> dict:
    """Forget a live Excel connection and its undo history. Does not close Excel or save the workbook."""
    path = _connection(connection_id)
    del _connections[connection_id], _undo[connection_id], _redo[connection_id]
    return {"disconnected": str(path)}
