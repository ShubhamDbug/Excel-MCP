"""Formula and named-range tools.

openpyxl stores formulas as text; Excel calculates them when the file is next
opened. Reading a formula cell returns the formula text, not a computed value.
"""

import re

from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter, quote_sheetname
from openpyxl.utils.cell import absolute_coordinate
from openpyxl.workbook.defined_name import DefinedName

from ..app import mcp
from ..errors import ExcelMCPError
from ..ranges import ensure_max_cells, parse_range, parse_single_cell
from ..session import manager

_NAME_RE = re.compile(r"[A-Za-z_][A-Za-z0-9_.]*")
_CELL_LIKE_RE = re.compile(r"[A-Za-z]{1,3}\d+")


def _normalize_formula(formula: str) -> str:
    formula = formula.strip()
    if not formula or formula == "=":
        raise ExcelMCPError("formula must not be empty.")
    return formula if formula.startswith("=") else "=" + formula


@mcp.tool()
def set_formula(session_id: str, cell: str, formula: str) -> dict:
    """Write an Excel formula to one cell, e.g. 'SUM(B2:B10)' (leading '='
    optional).

    Formulas are stored, not calculated — Excel evaluates them when the file
    is next opened. Reading the cell back returns the formula text.
    """
    session = manager.get(session_id)
    rng = parse_single_cell(session.workbook, cell)
    text = _normalize_formula(formula)
    rng.sheet.cell(row=rng.min_row, column=rng.min_col).value = text
    session.dirty = True
    return {"cell": rng.a1, "formula": text}


@mcp.tool()
def fill_formula(session_id: str, range: str, formula: str) -> dict:
    """Fill a range with a formula, adjusting relative references like Excel's
    fill handle.

    The formula is written as given to the range's top-left cell and
    translated for the rest: '=B2*2' filled into C2:C4 becomes '=B3*2' in C3
    and '=B4*2' in C4. Use $ to pin references ('=$B$1*B2').
    """
    session = manager.get(session_id)
    rng = parse_range(session.workbook, range)
    ensure_max_cells(rng)
    text = _normalize_formula(formula)
    origin = f"{get_column_letter(rng.min_col)}{rng.min_row}"
    translator = Translator(text, origin=origin)
    for row in rng.iter_rows():
        for cell in row:
            cell.value = translator.translate_formula(cell.coordinate)
    session.dirty = True
    return {"filled": rng.a1, "cells": rng.cell_count, "origin_formula": text}


@mcp.tool()
def get_formula(session_id: str, cell: str) -> dict:
    """Read the formula stored in a cell. formula is null when the cell holds
    a plain value instead of a formula."""
    wb = manager.get(session_id).workbook
    rng = parse_single_cell(wb, cell)
    value = rng.sheet.cell(row=rng.min_row, column=rng.min_col).value
    is_formula = isinstance(value, str) and value.startswith("=")
    return {
        "cell": rng.a1,
        "formula": value if is_formula else None,
        "is_formula": is_formula,
    }


def _validate_name(name: str) -> None:
    if not _NAME_RE.fullmatch(name) or len(name) > 255:
        raise ExcelMCPError(
            f"Invalid name '{name}': use letters, digits, underscores, or "
            "periods; must not start with a digit; no spaces."
        )
    if _CELL_LIKE_RE.fullmatch(name) or name.upper() in ("R", "C"):
        raise ExcelMCPError(
            f"Invalid name '{name}': Excel reserves names that look like cell "
            "references (e.g. 'A1') and the single letters R and C."
        )


@mcp.tool()
def define_named_range(session_id: str, name: str, range: str) -> dict:
    """Create a workbook-level named range, e.g. 'SalesData' for
    'Sheet1!A1:C10'. The name can then be used in formulas: '=SUM(SalesData)'.
    """
    _validate_name(name)
    session = manager.get(session_id)
    rng = parse_range(session.workbook, range)
    existing = {n.lower(): n for n in session.workbook.defined_names}
    if name.lower() in existing:
        raise ExcelMCPError(
            f"Name '{existing[name.lower()]}' already exists (names are "
            "case-insensitive). Call delete_named_range first to redefine it."
        )
    ref = f"{quote_sheetname(rng.sheet.title)}!{absolute_coordinate(rng.local_a1)}"
    session.workbook.defined_names[name] = DefinedName(name, attr_text=ref)
    session.dirty = True
    return {"name": name, "refers_to": ref}


@mcp.tool()
def list_named_ranges(session_id: str) -> dict:
    """List the workbook's defined names and the ranges they refer to."""
    wb = manager.get(session_id).workbook
    names = [
        {"name": dn.name, "refers_to": dn.value}
        for dn in wb.defined_names.values()
    ]
    return {"named_ranges": names, "count": len(names)}


@mcp.tool()
def delete_named_range(session_id: str, name: str) -> dict:
    """Delete a defined name. The cells it referred to are unaffected."""
    session = manager.get(session_id)
    names = session.workbook.defined_names
    if name not in names:
        available = ", ".join(sorted(names)) or "none"
        raise ExcelMCPError(f"No named range '{name}'. Defined names: {available}")
    del names[name]
    session.dirty = True
    return {"deleted": name}
