"""Formatting and beautification tools: fonts, fills, borders, widths, tables,
conditional formatting, and one-call style presets."""

import re
from copy import copy

from openpyxl.formatting.rule import (
    CellIsRule,
    ColorScaleRule,
    DataBarRule,
    FormulaRule,
)
from openpyxl.styles import Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.utils.cell import range_boundaries
from openpyxl.worksheet.table import Table, TableStyleInfo

from ..app import mcp
from ..errors import ExcelMCPError
from ..ranges import (
    MAX_COL,
    MAX_ROW,
    ensure_max_cells,
    parse_range,
    parse_single_cell,
    resolve_sheet,
)
from ..session import manager

NAMED_COLORS = {
    "black": "000000", "white": "FFFFFF", "red": "FF0000", "green": "00B050",
    "blue": "0070C0", "yellow": "FFFF00", "orange": "ED7D31", "purple": "7030A0",
    "gray": "808080", "grey": "808080", "dark_blue": "1F4E79",
    "light_gray": "D9D9D9", "light_grey": "D9D9D9", "light_blue": "DDEBF7",
    "light_green": "E2EFDA", "light_yellow": "FFF2CC", "light_red": "FCE4EC",
    "light_orange": "FBE5D6",
}

BORDER_STYLES = {
    "thin", "medium", "thick", "double", "dashed", "dotted", "hair",
    "dashDot", "dashDotDot", "mediumDashed", "mediumDashDot",
    "mediumDashDotDot", "slantDashDot",
}

NUMBER_FORMAT_ALIASES = {
    "general": "General",
    "integer": "#,##0",
    "decimal": "#,##0.00",
    "currency": "$#,##0.00",
    "percent": "0.0%",
    "date": "yyyy-mm-dd",
    "datetime": "yyyy-mm-dd hh:mm",
    "time": "hh:mm",
    "text": "@",
    "scientific": "0.00E+00",
}

CELL_VALUE_OPERATORS = {
    "greaterThan", "greaterThanOrEqual", "lessThan", "lessThanOrEqual",
    "equal", "notEqual", "between", "notBetween",
}

HORIZONTAL_ALIGNMENTS = {
    "left", "center", "right", "justify", "general", "fill",
    "distributed", "centerContinuous",
}
VERTICAL_ALIGNMENTS = {"top", "center", "bottom", "justify", "distributed"}

_NUMBER_TEXT_RE = re.compile(r"[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?")
_CELL_LIKE_NAME_RE = re.compile(r"[A-Za-z]{1,3}\d+")


def _color(value: str) -> str:
    """Normalize '#FF0000', 'ff0000', 'FFFF0000', or a named color to ARGB hex."""
    raw = value.strip().lstrip("#")
    if raw.lower() in NAMED_COLORS:
        raw = NAMED_COLORS[raw.lower()]
    if re.fullmatch(r"[0-9A-Fa-f]{6}", raw):
        raw = "FF" + raw
    if not re.fullmatch(r"[0-9A-Fa-f]{8}", raw):
        raise ExcelMCPError(
            f"Invalid color '{value}'. Use hex like '#FF0000' or a name: "
            f"{', '.join(sorted(set(NAMED_COLORS) - {'grey', 'light_grey'}))}"
        )
    return raw.upper()


def _solid_fill(color: str) -> PatternFill:
    argb = _color(color)
    return PatternFill(start_color=argb, end_color=argb, fill_type="solid")


def _capped_range(session_id: str, range: str):
    """Resolve session + range for a per-cell edit, enforcing the cell cap."""
    session = manager.get(session_id)
    rng = parse_range(session.workbook, range)
    ensure_max_cells(rng)
    return session, rng


def _result(rng) -> dict:
    return {"formatted": rng.a1, "cells": rng.cell_count}


def _parse_columns(spec: str) -> tuple[int, int]:
    """Parse 'B' or 'B:D' into (first_index, last_index)."""
    spec = spec.strip().upper()
    m = re.fullmatch(r"([A-Z]{1,3})(?::([A-Z]{1,3}))?", spec)
    if not m:
        raise ExcelMCPError(f"Invalid columns '{spec}'. Use a letter 'B' or range 'B:D'.")
    first = column_index_from_string(m.group(1))
    last = column_index_from_string(m.group(2)) if m.group(2) else first
    if max(first, last) > MAX_COL:
        raise ExcelMCPError(f"Invalid columns '{spec}': beyond Excel's last column XFD.")
    return min(first, last), max(first, last)


def _parse_rows(spec: str | int) -> tuple[int, int]:
    """Parse 2, '2', or '2:5' into (first_row, last_row)."""
    text = str(spec).strip()
    m = re.fullmatch(r"(\d+)(?::(\d+))?", text)
    numbers = [int(g) for g in m.groups() if g is not None] if m else []
    if not numbers or min(numbers) < 1 or max(numbers) > MAX_ROW:
        raise ExcelMCPError(
            f"Invalid rows '{spec}'. Use a number '2' or range '2:5' "
            f"(rows 1-{MAX_ROW:,})."
        )
    return min(numbers), max(numbers)


@mcp.tool()
def set_font(
    session_id: str,
    range: str,
    bold: bool | None = None,
    italic: bool | None = None,
    underline: bool | None = None,
    strikethrough: bool | None = None,
    size: float | None = None,
    color: str | None = None,
    font_name: str | None = None,
) -> dict:
    """Set font properties on every cell in a range. Only the properties you
    pass are changed; others are preserved.

    color accepts hex ('#FF0000') or names like red, blue, white, dark_blue.
    """
    session, rng = _capped_range(session_id, range)
    argb = _color(color) if color is not None else None
    for row in rng.iter_rows():
        for cell in row:
            font = copy(cell.font)
            if bold is not None:
                font.bold = bold
            if italic is not None:
                font.italic = italic
            if underline is not None:
                font.underline = "single" if underline else None
            if strikethrough is not None:
                font.strike = strikethrough
            if size is not None:
                font.size = size
            if argb is not None:
                font.color = argb
            if font_name is not None:
                font.name = font_name
            cell.font = font
    session.dirty = True
    return _result(rng)


@mcp.tool()
def set_fill_color(session_id: str, range: str, color: str) -> dict:
    """Set a solid background fill on every cell in a range.

    color accepts hex ('#FFFF00') or names like yellow, light_blue, light_gray.
    Pass 'none' to remove the fill.
    """
    session, rng = _capped_range(session_id, range)
    fill = PatternFill(fill_type=None) if color.strip().lower() == "none" else _solid_fill(color)
    for row in rng.iter_rows():
        for cell in row:
            cell.fill = fill
    session.dirty = True
    return _result(rng)


@mcp.tool()
def set_borders(
    session_id: str,
    range: str,
    style: str = "thin",
    color: str = "black",
    edges: list[str] | None = None,
) -> dict:
    """Draw borders on a range.

    edges: ["all"] (default) borders every cell on all sides, ["outline"] only
    the range perimeter, or any of ["top","bottom","left","right"] applied to
    every cell. style: thin, medium, thick, double, dashed, dotted, hair.
    """
    if style not in BORDER_STYLES:
        raise ExcelMCPError(
            f"Invalid border style '{style}'. Options: {', '.join(sorted(BORDER_STYLES))}"
        )
    edges = edges or ["all"]
    valid_edges = {"all", "outline", "top", "bottom", "left", "right"}
    bad = set(edges) - valid_edges
    if bad:
        raise ExcelMCPError(f"Invalid edges {sorted(bad)}. Options: {sorted(valid_edges)}")

    session, rng = _capped_range(session_id, range)
    side = Side(style=style, color=_color(color))

    for row in rng.iter_rows():
        for cell in row:
            border = copy(cell.border)
            if "all" in edges:
                border.top = border.bottom = border.left = border.right = side
            else:
                on_top = cell.row == rng.min_row
                on_bottom = cell.row == rng.max_row
                on_left = cell.column == rng.min_col
                on_right = cell.column == rng.max_col
                if "outline" in edges:
                    if on_top:
                        border.top = side
                    if on_bottom:
                        border.bottom = side
                    if on_left:
                        border.left = side
                    if on_right:
                        border.right = side
                if "top" in edges:
                    border.top = side
                if "bottom" in edges:
                    border.bottom = side
                if "left" in edges:
                    border.left = side
                if "right" in edges:
                    border.right = side
            cell.border = border
    session.dirty = True
    return _result(rng)


@mcp.tool()
def set_alignment(
    session_id: str,
    range: str,
    horizontal: str | None = None,
    vertical: str | None = None,
    wrap_text: bool | None = None,
    text_rotation: int | None = None,
) -> dict:
    """Set text alignment on a range.

    horizontal: left, center, right, justify. vertical: top, center, bottom.
    text_rotation: degrees 0-180.
    """
    if horizontal is not None and horizontal not in HORIZONTAL_ALIGNMENTS:
        raise ExcelMCPError(
            f"Invalid horizontal alignment '{horizontal}'. "
            f"Options: {', '.join(sorted(HORIZONTAL_ALIGNMENTS))}"
        )
    if vertical is not None and vertical not in VERTICAL_ALIGNMENTS:
        raise ExcelMCPError(
            f"Invalid vertical alignment '{vertical}'. "
            f"Options: {', '.join(sorted(VERTICAL_ALIGNMENTS))}"
        )
    if text_rotation is not None and not 0 <= text_rotation <= 180:
        raise ExcelMCPError("text_rotation must be between 0 and 180 degrees.")

    session, rng = _capped_range(session_id, range)
    for row in rng.iter_rows():
        for cell in row:
            align = copy(cell.alignment)
            if horizontal is not None:
                align.horizontal = horizontal
            if vertical is not None:
                align.vertical = vertical
            if wrap_text is not None:
                align.wrap_text = wrap_text
            if text_rotation is not None:
                align.text_rotation = text_rotation
            cell.alignment = align
    session.dirty = True
    return _result(rng)


@mcp.tool()
def set_number_format(session_id: str, range: str, number_format: str) -> dict:
    """Set the number format for a range.

    Accepts an alias — general, integer, decimal, currency, percent, date,
    datetime, time, text, scientific — or any Excel format code like
    '#,##0.00 "kg"' or '€#,##0.00'.
    """
    session, rng = _capped_range(session_id, range)
    code = NUMBER_FORMAT_ALIASES.get(number_format.strip().lower(), number_format)
    for row in rng.iter_rows():
        for cell in row:
            cell.number_format = code
    session.dirty = True
    return {**_result(rng), "number_format": code}


@mcp.tool()
def set_column_width(session_id: str, columns: str, width: float, sheet: str | None = None) -> dict:
    """Set the width of one column ('B') or a span ('B:D'). Width is in
    Excel character units (default column width is about 8.4)."""
    if width <= 0:
        raise ExcelMCPError("width must be positive.")
    session = manager.get(session_id)
    ws = resolve_sheet(session.workbook, sheet)
    first, last = _parse_columns(columns)
    for idx in range(first, last + 1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    session.dirty = True
    return {
        "columns": f"{get_column_letter(first)}:{get_column_letter(last)}",
        "width": width,
        "sheet": ws.title,
    }


@mcp.tool()
def set_row_height(session_id: str, rows: str, height: float, sheet: str | None = None) -> dict:
    """Set the height of one row ('2') or a span ('2:5'), in points."""
    if height <= 0:
        raise ExcelMCPError("height must be positive.")
    session = manager.get(session_id)
    ws = resolve_sheet(session.workbook, sheet)
    first, last = _parse_rows(rows)
    for idx in range(first, last + 1):
        ws.row_dimensions[idx].height = height
    session.dirty = True
    return {"rows": f"{first}:{last}", "height": height, "sheet": ws.title}


@mcp.tool()
def auto_fit_columns(session_id: str, columns: str | None = None, sheet: str | None = None) -> dict:
    """Approximate Excel's auto-fit: size each column to its longest value.

    columns like 'A:F'; omit to fit every used column. Widths are clamped
    to the 8-80 range.
    """
    session = manager.get(session_id)
    ws = resolve_sheet(session.workbook, sheet)
    if columns:
        first, last = _parse_columns(columns)
    else:
        first, last = 1, ws.max_column
    # nothing beyond the used area has content, so don't materialize it
    last = min(last, ws.max_column)

    longest: dict[int, int] = {}
    if first <= last:
        for row in ws.iter_rows(min_col=first, max_col=last):
            for cell in row:
                value = cell.value
                if value is not None:
                    length = len(str(value))
                    if length > longest.get(cell.column, 0):
                        longest[cell.column] = length

    widths = {}
    for idx in sorted(longest):
        letter = get_column_letter(idx)
        widths[letter] = min(max(longest[idx] + 2, 8), 80)
        ws.column_dimensions[letter].width = widths[letter]
    session.dirty = True
    return {"sheet": ws.title, "widths": widths}


@mcp.tool()
def merge_cells(session_id: str, range: str) -> dict:
    """Merge a range into one cell. Only the top-left value is kept."""
    session, rng = _capped_range(session_id, range)
    if rng.cell_count == 1:
        raise ExcelMCPError("Cannot merge a single cell; give a range like 'A1:C1'.")
    for m in rng.sheet.merged_cells.ranges:
        if (m.min_row <= rng.max_row and m.max_row >= rng.min_row
                and m.min_col <= rng.max_col and m.max_col >= rng.min_col):
            raise ExcelMCPError(
                f"Range {rng.a1} overlaps the existing merged range {m.coord}. "
                "Unmerge it first with unmerge_cells."
            )
    rng.sheet.merge_cells(rng.local_a1)
    session.dirty = True
    return {"merged": rng.a1}


@mcp.tool()
def unmerge_cells(session_id: str, range: str) -> dict:
    """Unmerge a previously merged range (must match the merged area exactly)."""
    session = manager.get(session_id)
    rng = parse_range(session.workbook, range)
    merged = [str(m) for m in rng.sheet.merged_cells.ranges]
    if rng.local_a1 not in merged:
        raise ExcelMCPError(
            f"'{rng.local_a1}' is not a merged range on '{rng.sheet.title}'. "
            f"Merged ranges: {merged or 'none'}"
        )
    rng.sheet.unmerge_cells(rng.local_a1)
    session.dirty = True
    return {"unmerged": rng.a1}


@mcp.tool()
def freeze_panes(session_id: str, cell: str | None = None, sheet: str | None = None) -> dict:
    """Freeze rows above and columns left of the given cell.

    'A2' freezes row 1; 'B1' freezes column A; 'B2' freezes both. Omit cell
    (or pass 'A1') to unfreeze.
    """
    session = manager.get(session_id)
    if cell is None:
        ws = resolve_sheet(session.workbook, sheet)
        target = None
    else:
        rng = parse_single_cell(session.workbook, cell, default_sheet=sheet)
        ws = rng.sheet
        target = None if rng.local_a1 == "A1" else rng.local_a1
    ws.freeze_panes = target
    session.dirty = True
    return {"sheet": ws.title, "frozen_at": target or "unfrozen"}


@mcp.tool()
def format_as_table(
    session_id: str,
    range: str,
    style: str = "TableStyleMedium9",
    table_name: str | None = None,
    banded_rows: bool = True,
) -> dict:
    """Convert a range into a native Excel table with a built-in style.

    The first row of the range must be unique, non-empty headers. Styles are
    Excel's built-ins: TableStyleLight1-21, TableStyleMedium1-28, TableStyleDark1-11.
    """
    session = manager.get(session_id)
    rng = parse_range(session.workbook, range)
    if rng.max_row == rng.min_row:
        raise ExcelMCPError("Table range needs a header row plus at least one data row.")

    existing = {
        name.lower(): name
        for ws in session.workbook.worksheets for name in ws.tables
    }
    if table_name is None:
        n = 1
        while f"table{n}" in existing:
            n += 1
        table_name = f"Table{n}"
    elif not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", table_name):
        raise ExcelMCPError(
            f"Invalid table name '{table_name}': use letters, digits, underscores; no spaces."
        )
    elif _CELL_LIKE_NAME_RE.fullmatch(table_name) or table_name.upper() in ("R", "C"):
        raise ExcelMCPError(
            f"Invalid table name '{table_name}': Excel reserves names that look "
            "like cell references (e.g. 'C4') and the single letters R and C."
        )
    elif table_name.lower() in existing:
        raise ExcelMCPError(
            f"Table name '{table_name}' already exists (names are case-insensitive). "
            f"Existing: {sorted(existing.values())}"
        )

    header_row = next(rng.sheet.iter_rows(
        min_row=rng.min_row, max_row=rng.min_row,
        min_col=rng.min_col, max_col=rng.max_col,
    ))
    headers = [str(c.value).strip() if c.value is not None else "" for c in header_row]
    blanks = [
        f"{get_column_letter(cell.column)}{cell.row}"
        for cell, text in zip(header_row, headers) if not text
    ]
    if blanks:
        raise ExcelMCPError(
            f"Table header row has empty cell(s): {', '.join(blanks)}. "
            "Fill every header cell before creating the table."
        )
    lowered = [h.lower() for h in headers]
    dupes = sorted({h for h in headers if lowered.count(h.lower()) > 1})
    if dupes:
        raise ExcelMCPError(
            f"Table headers must be unique (Excel ignores case); duplicated: "
            f"{', '.join(dupes)}. Rename them first."
        )

    for other in rng.sheet.tables.values():
        c1, r1, c2, r2 = range_boundaries(other.ref)
        if (r1 <= rng.max_row and r2 >= rng.min_row
                and c1 <= rng.max_col and c2 >= rng.min_col):
            raise ExcelMCPError(
                f"Range {rng.a1} overlaps the existing table "
                f"'{other.displayName}' ({other.ref}). Tables cannot overlap."
            )

    table = Table(displayName=table_name, ref=rng.local_a1)
    table.tableStyleInfo = TableStyleInfo(
        name=style, showRowStripes=banded_rows, showColumnStripes=False
    )
    rng.sheet.add_table(table)
    session.dirty = True
    return {"table": table_name, "range": rng.a1, "style": style}


def _cf_operand(value) -> str:
    """Render a Python value as an Excel formula operand for a cell_value rule."""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float)):
        return str(value)
    text = str(value)
    if _NUMBER_TEXT_RE.fullmatch(text.strip()):
        return text.strip()  # numeric string: compare as a number, not as text
    return '"' + text.replace('"', '""') + '"'


@mcp.tool()
def apply_conditional_formatting(
    session_id: str,
    range: str,
    rule_type: str,
    colors: list[str] | None = None,
    operator: str | None = None,
    values: list[str | int | float] | None = None,
    formula: str | None = None,
    fill_color: str = "light_red",
    font_color: str | None = None,
) -> dict:
    """Add a conditional formatting rule to a range.

    rule_type:
    - 'color_scale': gradient by value; colors = 2 or 3 hex/named colors
      (default red-yellow-green).
    - 'data_bar': in-cell bars; colors = [bar_color] (default blue).
    - 'cell_value': highlight cells matching operator (greaterThan, lessThan,
      equal, notEqual, between, notBetween, greaterThanOrEqual,
      lessThanOrEqual) against values (two values for between); uses
      fill_color/font_color.
    - 'formula': highlight where an Excel formula (relative to the range's
      top-left cell) is TRUE, e.g. 'ISBLANK(A2)'; uses fill_color/font_color.
    """
    session = manager.get(session_id)
    rng = parse_range(session.workbook, range)

    if rule_type == "color_scale":
        scale = [_color(c) for c in (colors or ["F8696B", "FFEB84", "63BE7B"])]
        if len(scale) == 2:
            rule = ColorScaleRule(
                start_type="min", start_color=scale[0],
                end_type="max", end_color=scale[1],
            )
        elif len(scale) == 3:
            rule = ColorScaleRule(
                start_type="min", start_color=scale[0],
                mid_type="percentile", mid_value=50, mid_color=scale[1],
                end_type="max", end_color=scale[2],
            )
        else:
            raise ExcelMCPError("color_scale needs exactly 2 or 3 colors.")
    elif rule_type == "data_bar":
        if colors and len(colors) > 1:
            raise ExcelMCPError("data_bar takes a single color, e.g. colors=['blue'].")
        bar = _color(colors[0]) if colors else "FF638EC6"
        rule = DataBarRule(start_type="min", end_type="max", color=bar, showValue=True)
    elif rule_type == "cell_value":
        if operator not in CELL_VALUE_OPERATORS:
            raise ExcelMCPError(
                f"cell_value needs operator, one of: {', '.join(sorted(CELL_VALUE_OPERATORS))}"
            )
        needed = 2 if operator in ("between", "notBetween") else 1
        if not values or len(values) != needed:
            raise ExcelMCPError(f"Operator '{operator}' needs exactly {needed} value(s).")
        rule = CellIsRule(
            operator=operator,
            formula=[_cf_operand(v) for v in values],
            fill=_solid_fill(fill_color),
            font=Font(color=_color(font_color)) if font_color else None,
        )
    elif rule_type == "formula":
        if not formula:
            raise ExcelMCPError("rule_type 'formula' needs the formula parameter.")
        rule = FormulaRule(
            formula=[formula.lstrip("=")],
            fill=_solid_fill(fill_color),
            font=Font(color=_color(font_color)) if font_color else None,
        )
    else:
        raise ExcelMCPError(
            f"Unknown rule_type '{rule_type}'. "
            "Options: color_scale, data_bar, cell_value, formula."
        )

    rng.sheet.conditional_formatting.add(rng.local_a1, rule)
    session.dirty = True
    return {"range": rng.a1, "rule_type": rule_type}


def _preset_header(rng):
    """Bold white text on dark blue fill, centered."""
    fill = _solid_fill("dark_blue")
    white = _color("white")
    for row in rng.iter_rows():
        for cell in row:
            font = copy(cell.font)
            font.bold = True
            font.color = white
            cell.font = font
            cell.fill = fill
            align = copy(cell.alignment)
            align.horizontal = "center"
            align.vertical = "center"
            cell.alignment = align


def _preset_title(rng):
    """Large bold text (size 16)."""
    for row in rng.iter_rows():
        for cell in row:
            font = copy(cell.font)
            font.bold = True
            font.size = 16
            cell.font = font


def _preset_zebra(rng):
    """Alternate rows filled light gray (first row left as header)."""
    fill = _solid_fill("light_gray")
    for r_off, row in enumerate(rng.iter_rows()):
        if r_off % 2 == 1:
            for cell in row:
                cell.fill = fill


def _preset_currency(rng):
    """Number format $#,##0.00."""
    for row in rng.iter_rows():
        for cell in row:
            cell.number_format = NUMBER_FORMAT_ALIASES["currency"]


def _preset_percent(rng):
    """Number format 0.0%."""
    for row in rng.iter_rows():
        for cell in row:
            cell.number_format = NUMBER_FORMAT_ALIASES["percent"]


def _preset_highlight(rng):
    """Yellow fill."""
    fill = _solid_fill("yellow")
    for row in rng.iter_rows():
        for cell in row:
            cell.fill = fill


def _preset_total_row(rng):
    """Bold with a double top border."""
    side = Side(style="double", color="FF000000")
    for row in rng.iter_rows():
        for cell in row:
            font = copy(cell.font)
            font.bold = True
            cell.font = font
            border = copy(cell.border)
            border.top = side
            cell.border = border


STYLE_PRESETS = {
    "header": _preset_header,
    "title": _preset_title,
    "zebra": _preset_zebra,
    "currency": _preset_currency,
    "percent": _preset_percent,
    "highlight": _preset_highlight,
    "total_row": _preset_total_row,
}


@mcp.tool()
def apply_style_preset(session_id: str, range: str, preset: str) -> dict:
    """Apply a common style in one call.

    Presets: header (bold white on dark blue, centered), title (large bold),
    zebra (banded rows, first row skipped), currency, percent,
    highlight (yellow fill), total_row (bold, double top border).
    """
    if preset not in STYLE_PRESETS:
        raise ExcelMCPError(
            f"Unknown preset '{preset}'. Options: {', '.join(STYLE_PRESETS)}"
        )
    session, rng = _capped_range(session_id, range)
    STYLE_PRESETS[preset](rng)
    session.dirty = True
    return {**_result(rng), "preset": preset}


@mcp.tool()
def get_cell_format(session_id: str, cell: str) -> dict:
    """Inspect a cell's formatting: font, fill, alignment, borders, number
    format, dimensions, and merge status."""
    wb = manager.get(session_id).workbook
    rng = parse_single_cell(wb, cell)
    ws = rng.sheet
    c = ws.cell(row=rng.min_row, column=rng.min_col)

    def rgb(color):
        # theme/indexed colors have no meaningful .rgb — openpyxl returns a
        # descriptor placeholder string for them
        if color is None or getattr(color, "type", None) != "rgb":
            return None
        value = color.rgb
        return value if isinstance(value, str) else None

    merged_in = next(
        (m for m in ws.merged_cells.ranges
         if m.min_row <= c.row <= m.max_row and m.min_col <= c.column <= m.max_col),
        None,
    )
    # styles of a merged area live on its top-left (anchor) cell
    style_cell = ws.cell(row=merged_in.min_row, column=merged_in.min_col) if merged_in else c

    col_letter = get_column_letter(c.column)
    # membership checks first: plain indexing auto-creates dimension entries
    column_width = (
        ws.column_dimensions[col_letter].width
        if col_letter in ws.column_dimensions else None
    )
    row_height = (
        ws.row_dimensions[c.row].height
        if c.row in ws.row_dimensions else None
    )

    return {
        "cell": rng.a1,
        "font": {
            "name": style_cell.font.name, "size": style_cell.font.size,
            "bold": style_cell.font.bold, "italic": style_cell.font.italic,
            "underline": style_cell.font.underline,
            "color": rgb(style_cell.font.color),
        },
        "fill_color": (
            rgb(style_cell.fill.start_color)
            if style_cell.fill.fill_type == "solid" else None
        ),
        "number_format": style_cell.number_format,
        "alignment": {
            "horizontal": style_cell.alignment.horizontal,
            "vertical": style_cell.alignment.vertical,
            "wrap_text": style_cell.alignment.wrap_text,
        },
        "borders": {
            side: getattr(style_cell.border, side).style
            for side in ("top", "bottom", "left", "right")
        },
        "column_width": column_width,
        "row_height": row_height,
        "merged_range": str(merged_in) if merged_in else None,
    }
