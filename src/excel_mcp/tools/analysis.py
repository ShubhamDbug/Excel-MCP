"""Analysis tools: data validation, sorting, filtering, de-duplication."""

import re
from datetime import date, datetime, time

from openpyxl.utils import column_index_from_string
from openpyxl.worksheet.datavalidation import DataValidation

from ..app import mcp
from ..errors import ExcelMCPError
from ..ranges import ensure_max_cells, parse_range, resolve_sheet
from ..session import manager

VALIDATION_TYPES = {"list", "whole", "decimal", "date", "text_length", "custom"}
# openpyxl/OOXML spells this one differently than our tool surface
_VALIDATION_TYPE_MAP = {"text_length": "textLength"}

DV_OPERATORS = {
    "between", "notBetween", "equal", "notEqual",
    "greaterThan", "greaterThanOrEqual", "lessThan", "lessThanOrEqual",
}

_COLUMN_RE = re.compile(r"[A-Za-z]{1,3}")


def _dv_value(validation_type: str, value) -> str:
    """Render one validation bound as an Excel formula token."""
    if validation_type == "date":
        try:
            d = date.fromisoformat(str(value))
        except ValueError:
            raise ExcelMCPError(
                f"Invalid date '{value}': use ISO format like '2026-01-31'."
            ) from None
        return f"DATE({d.year},{d.month},{d.day})"
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        try:
            float(str(value))
        except ValueError:
            raise ExcelMCPError(
                f"'{validation_type}' validation needs numeric values, got '{value}'."
            ) from None
    return str(value)


@mcp.tool()
def add_data_validation(
    session_id: str,
    range: str,
    validation_type: str,
    options: list[str] | None = None,
    operator: str | None = None,
    values: list[str | int | float] | None = None,
    formula: str | None = None,
    allow_blank: bool = True,
    error_message: str | None = None,
    prompt: str | None = None,
) -> dict:
    """Add a data-validation input rule to a range.

    validation_type:
    - 'list': in-cell dropdown; pass options=["Yes","No"] (literal values) or
      formula='=$F$1:$F$5' to source the choices from cells.
    - 'whole', 'decimal', 'date', 'text_length': pass operator (between,
      notBetween, equal, notEqual, greaterThan, greaterThanOrEqual, lessThan,
      lessThanOrEqual) and values (two for between/notBetween, otherwise one).
      Dates are ISO strings like '2026-01-31'.
    - 'custom': pass formula, e.g. '=ISNUMBER(A2)'.

    error_message customizes the rejection dialog; prompt shows a tooltip when
    the cell is selected. Rules take effect when the file is used in Excel.
    """
    if validation_type not in VALIDATION_TYPES:
        raise ExcelMCPError(
            f"Unknown validation_type '{validation_type}'. "
            f"Options: {', '.join(sorted(VALIDATION_TYPES))}"
        )
    session = manager.get(session_id)
    rng = parse_range(session.workbook, range)

    op = None
    formula1 = formula2 = None
    if validation_type == "list":
        if formula:
            formula1 = formula.lstrip("=")
        elif options:
            bad = [str(o) for o in options if "," in str(o)]
            if bad:
                raise ExcelMCPError(
                    f"Dropdown options must not contain commas: {bad}. Put the "
                    "options in cells and pass formula='=$F$1:$F$5' instead."
                )
            joined = ",".join(str(o) for o in options)
            if len(joined) > 255:
                raise ExcelMCPError(
                    "Dropdown list too long (Excel caps it at 255 characters). "
                    "Put the options in cells and reference them with formula=."
                )
            formula1 = f'"{joined}"'
        else:
            raise ExcelMCPError("'list' needs options=[...] or formula=.")
    elif validation_type == "custom":
        if not formula:
            raise ExcelMCPError("'custom' needs the formula parameter.")
        formula1 = formula.lstrip("=")
    else:
        if operator not in DV_OPERATORS:
            raise ExcelMCPError(
                f"'{validation_type}' needs operator, one of: "
                f"{', '.join(sorted(DV_OPERATORS))}"
            )
        needed = 2 if operator in ("between", "notBetween") else 1
        if not values or len(values) != needed:
            raise ExcelMCPError(f"Operator '{operator}' needs exactly {needed} value(s).")
        rendered = [_dv_value(validation_type, v) for v in values]
        formula1 = rendered[0]
        formula2 = rendered[1] if needed == 2 else None
        op = operator

    dv = DataValidation(
        type=_VALIDATION_TYPE_MAP.get(validation_type, validation_type),
        operator=op,
        formula1=formula1,
        formula2=formula2,
        allow_blank=allow_blank,
    )
    dv.showErrorMessage = True  # reject invalid input instead of just flagging it
    if error_message:
        dv.error = error_message
        dv.errorTitle = "Invalid input"
    if prompt:
        dv.prompt = prompt
        dv.promptTitle = "Input help"
        dv.showInputMessage = True

    rng.sheet.add_data_validation(dv)
    dv.add(rng.local_a1)
    session.dirty = True
    return {"range": rng.a1, "validation_type": validation_type}


def _sort_key(value):
    """Excel's ascending order: numbers (incl. dates), then text, then bools."""
    if isinstance(value, bool):
        return (2, int(value), "")
    if isinstance(value, datetime):
        day_fraction = (value.hour * 3600 + value.minute * 60 + value.second) / 86400
        return (0, value.toordinal() + day_fraction, "")
    if isinstance(value, date):
        return (0, value.toordinal(), "")
    if isinstance(value, time):
        return (0, (value.hour * 3600 + value.minute * 60 + value.second) / 86400, "")
    if isinstance(value, (int, float)):
        return (0, value, "")
    return (1, 0, str(value).casefold())


@mcp.tool()
def sort_range(
    session_id: str,
    range: str,
    by_column: str,
    descending: bool = False,
    has_header: bool = False,
) -> dict:
    """Sort the rows of a range by one column's values.

    by_column is the sheet column letter (e.g. 'B') and must fall inside the
    range. Set has_header=true if the range's first row is a header to keep in
    place. Numbers and dates sort before text; blank cells always sort last.
    Only values move — formatting stays put, and formulas move as text (their
    relative references are NOT adjusted). For multi-key sorts, call once per
    key from least to most significant column (the sort is stable).
    """
    session = manager.get(session_id)
    rng = parse_range(session.workbook, range)
    ensure_max_cells(rng)

    spec = by_column.strip().upper()
    if not _COLUMN_RE.fullmatch(spec):
        raise ExcelMCPError(f"Invalid by_column '{by_column}': use a letter like 'B'.")
    col_idx = column_index_from_string(spec)
    if not rng.min_col <= col_idx <= rng.max_col:
        raise ExcelMCPError(f"Column {spec} is outside the range {rng.a1}.")
    key_pos = col_idx - rng.min_col

    first_data_row = rng.min_row + 1 if has_header else rng.min_row
    if first_data_row > rng.max_row:
        return {"sorted": rng.a1, "rows": 0, "by_column": spec, "descending": descending}

    rows = [
        [cell.value for cell in row]
        for row in rng.sheet.iter_rows(
            min_row=first_data_row, max_row=rng.max_row,
            min_col=rng.min_col, max_col=rng.max_col,
        )
    ]

    def is_blank(row_values):
        v = row_values[key_pos]
        return v is None or (isinstance(v, str) and not v.strip())

    filled = [r for r in rows if not is_blank(r)]
    blank_rows = [r for r in rows if is_blank(r)]
    filled.sort(key=lambda r: _sort_key(r[key_pos]), reverse=descending)

    for r_off, row_values in enumerate(filled + blank_rows):
        for c_off, value in enumerate(row_values):
            rng.sheet.cell(
                row=first_data_row + r_off, column=rng.min_col + c_off
            ).value = value
    session.dirty = True
    return {
        "sorted": rng.a1, "rows": len(rows),
        "by_column": spec, "descending": descending,
    }


@mcp.tool()
def set_auto_filter(
    session_id: str,
    range: str | None = None,
    sheet: str | None = None,
    remove: bool = False,
) -> dict:
    """Add Excel's filter dropdowns to a data range (one filter per sheet).

    range should cover the header row plus data, e.g. 'A1:D50'; omit it to
    use the sheet's whole used range. Pass remove=true to clear the sheet's
    filter. This adds the filter UI — choosing filter values happens in Excel.
    """
    session = manager.get(session_id)
    if remove:
        ws = resolve_sheet(session.workbook, sheet)
        ws.auto_filter.ref = None
        session.dirty = True
        return {"sheet": ws.title, "auto_filter": None}

    if range is None:
        ws = resolve_sheet(session.workbook, sheet)
        ws.auto_filter.ref = ws.dimensions
        target = f"{ws.title}!{ws.dimensions}"
    else:
        rng = parse_range(session.workbook, range, default_sheet=sheet)
        ws = rng.sheet
        ws.auto_filter.ref = rng.local_a1
        target = rng.a1
    session.dirty = True
    return {"sheet": ws.title, "auto_filter": target}


@mcp.tool()
def remove_duplicates(
    session_id: str,
    range: str,
    columns: list[str] | None = None,
    has_header: bool = False,
) -> dict:
    """Delete duplicate rows within a range, keeping each first occurrence.

    columns lists the sheet column letters that decide uniqueness, e.g.
    ["A","C"] (each must fall inside the range); omit to compare whole rows.
    Text comparison ignores case, like Excel's Remove Duplicates. Set
    has_header=true to leave the range's first row in place. Remaining rows
    shift up and the freed rows at the bottom are cleared. Only values are
    compared and moved, not formatting.
    """
    session = manager.get(session_id)
    rng = parse_range(session.workbook, range)
    ensure_max_cells(rng)
    n_cols = rng.max_col - rng.min_col + 1

    key_positions = None
    if columns:
        key_positions = []
        for letter in columns:
            spec = letter.strip().upper()
            if not _COLUMN_RE.fullmatch(spec):
                raise ExcelMCPError(f"Invalid column '{letter}': use a letter like 'B'.")
            idx = column_index_from_string(spec)
            if not rng.min_col <= idx <= rng.max_col:
                raise ExcelMCPError(f"Column {spec} is outside the range {rng.a1}.")
            key_positions.append(idx - rng.min_col)

    def norm(value):
        if isinstance(value, bool):
            return value
        if isinstance(value, (int, float)):
            return float(value)
        if isinstance(value, str):
            return value.casefold()
        return value

    def row_key(row_values):
        picked = (
            [row_values[p] for p in key_positions]
            if key_positions is not None else row_values
        )
        return tuple(norm(v) for v in picked)

    first_data_row = rng.min_row + 1 if has_header else rng.min_row
    rows = [
        [cell.value for cell in row]
        for row in rng.sheet.iter_rows(
            min_row=first_data_row, max_row=rng.max_row,
            min_col=rng.min_col, max_col=rng.max_col,
        )
    ] if first_data_row <= rng.max_row else []

    seen = set()
    kept = []
    for row_values in rows:
        key = row_key(row_values)
        if key not in seen:
            seen.add(key)
            kept.append(row_values)

    removed = len(rows) - len(kept)
    if removed:
        blank = [None] * n_cols
        for r_off, _ in enumerate(rows):
            source = kept[r_off] if r_off < len(kept) else blank
            for c_off, value in enumerate(source):
                rng.sheet.cell(
                    row=first_data_row + r_off, column=rng.min_col + c_off
                ).value = value
        session.dirty = True
    return {"range": rng.a1, "removed": removed, "remaining": len(kept)}
