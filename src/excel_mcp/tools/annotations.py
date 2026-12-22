"""Cell annotations: comments and hyperlinks."""

from copy import copy

from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink

from ..app import mcp
from ..errors import ExcelMCPError
from ..ranges import parse_single_cell, resolve_sheet
from ..session import manager

LINK_FONT_COLOR = "FF0563C1"  # Excel's hyperlink blue


@mcp.tool()
def add_comment(session_id: str, cell: str, text: str, author: str = "Excel MCP") -> dict:
    """Attach a comment (note) to a cell. Replaces any existing comment."""
    if not text.strip():
        raise ExcelMCPError("Comment text must not be empty.")
    session = manager.get(session_id)
    rng = parse_single_cell(session.workbook, cell)
    rng.sheet.cell(row=rng.min_row, column=rng.min_col).comment = Comment(text, author)
    session.dirty = True
    return {"cell": rng.a1, "author": author}


@mcp.tool()
def get_comments(session_id: str, sheet: str | None = None) -> dict:
    """List all comments on a sheet with their cells, text, and authors."""
    wb = manager.get(session_id).workbook
    ws = resolve_sheet(wb, sheet)
    comments = [
        {
            "cell": f"{get_column_letter(c.column)}{c.row}",
            "text": c.comment.text,
            "author": c.comment.author,
        }
        for row in ws.iter_rows()
        for c in row
        if c.comment is not None
    ]
    return {"sheet": ws.title, "comments": comments, "count": len(comments)}


@mcp.tool()
def delete_comment(session_id: str, cell: str) -> dict:
    """Remove the comment from a cell."""
    session = manager.get(session_id)
    rng = parse_single_cell(session.workbook, cell)
    c = rng.sheet.cell(row=rng.min_row, column=rng.min_col)
    if c.comment is None:
        commented = [
            f"{get_column_letter(x.column)}{x.row}"
            for row in rng.sheet.iter_rows() for x in row if x.comment
        ]
        raise ExcelMCPError(
            f"No comment on {rng.a1}. Cells with comments: "
            f"{', '.join(commented) or 'none'}"
        )
    c.comment = None
    if not session.workbook.vba_archive and not any(x.comment for x in rng.sheet._cells.values()):
        rng.sheet.legacy_drawing = None
    session.dirty = True
    return {"deleted_from": rng.a1}


@mcp.tool()
def set_hyperlink(session_id: str, cell: str, url: str, display: str | None = None) -> dict:
    """Turn a cell into a hyperlink.

    url can be external ('https://example.com', 'mailto:a@b.com') or internal
    to the workbook with a '#' prefix ('#Sheet2!A1'). display sets the cell
    text; if omitted, an empty cell shows the url. The cell is styled as a
    link (blue, underlined).
    """
    url = url.strip()
    if not url:
        raise ExcelMCPError("url must not be empty.")
    session = manager.get(session_id)
    rng = parse_single_cell(session.workbook, cell)
    c = rng.sheet.cell(row=rng.min_row, column=rng.min_col)

    if url.startswith("#"):
        location = url[1:]
        if not location:
            raise ExcelMCPError("Internal link needs a target after '#', e.g. '#Sheet2!A1'.")
        c.hyperlink = Hyperlink(ref=rng.local_a1, location=location)
        target = url
    else:
        c.hyperlink = url
        target = url

    if display is not None:
        c.value = display
    elif c.value is None:
        c.value = url.lstrip("#")

    font = copy(c.font)
    font.color = LINK_FONT_COLOR
    font.underline = "single"
    c.font = font
    session.dirty = True
    return {"cell": rng.a1, "url": target, "display": c.value}


@mcp.tool()
def remove_hyperlink(session_id: str, cell: str) -> dict:
    """Remove the hyperlink from a cell. The cell value and formatting stay."""
    session = manager.get(session_id)
    rng = parse_single_cell(session.workbook, cell)
    c = rng.sheet.cell(row=rng.min_row, column=rng.min_col)
    if c.hyperlink is None:
        raise ExcelMCPError(f"{rng.a1} has no hyperlink.")
    c.hyperlink = None
    session.dirty = True
    return {"cell": rng.a1, "hyperlink": None}
