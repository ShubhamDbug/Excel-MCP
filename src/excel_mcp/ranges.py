"""Parsing and validation for A1-style range references.

Every tool accepts a single string reference in one of these forms:
    "A1"                 single cell on the active sheet
    "A1:C10"             range on the active sheet
    "Sheet1!A1:C10"      range on a named sheet
    "'My Sheet'!A1:C10"  sheet names with spaces, quoted Excel-style
"""

import re
from dataclasses import dataclass

from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from .errors import InvalidRangeError, SheetNotFoundError

_CELL_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?([0-9]+)$")


@dataclass
class RangeRef:
    """A resolved, validated rectangular range on a specific worksheet."""

    sheet: Worksheet
    min_row: int
    min_col: int
    max_row: int
    max_col: int

    @property
    def a1(self) -> str:
        start = f"{get_column_letter(self.min_col)}{self.min_row}"
        end = f"{get_column_letter(self.max_col)}{self.max_row}"
        ref = start if start == end else f"{start}:{end}"
        return f"{self.sheet.title}!{ref}"

    @property
    def cell_count(self) -> int:
        return (self.max_row - self.min_row + 1) * (self.max_col - self.min_col + 1)


def split_sheet_ref(ref: str) -> tuple[str | None, str]:
    """Split 'Sheet1!A1:C10' into ('Sheet1', 'A1:C10'). Sheet part may be None."""
    ref = ref.strip()
    if "!" not in ref:
        return None, ref
    sheet_part, _, cell_part = ref.rpartition("!")
    sheet_part = sheet_part.strip()
    if len(sheet_part) >= 2 and sheet_part[0] == "'" and sheet_part[-1] == "'":
        sheet_part = sheet_part[1:-1].replace("''", "'")
    if not sheet_part:
        raise InvalidRangeError(ref, "empty sheet name before '!'")
    return sheet_part, cell_part.strip()


def resolve_sheet(wb: Workbook, sheet_name: str | None) -> Worksheet:
    """Return the named sheet, or the active sheet when name is None."""
    if sheet_name is None:
        return wb.active
    if sheet_name not in wb.sheetnames:
        raise SheetNotFoundError(sheet_name, wb.sheetnames)
    return wb[sheet_name]


def _parse_cell(ref: str, part: str) -> tuple[int, int]:
    m = _CELL_RE.match(part)
    if not m:
        raise InvalidRangeError(ref, f"'{part}' is not a valid cell address")
    col = column_index_from_string(m.group(1).upper())
    row = int(m.group(2))
    if row < 1 or row > 1_048_576 or col > 16_384:
        raise InvalidRangeError(ref, f"'{part}' is outside Excel's grid limits")
    return row, col


def parse_range(wb: Workbook, ref: str) -> RangeRef:
    """Parse and validate a reference string against a workbook."""
    sheet_name, cell_part = split_sheet_ref(ref)
    sheet = resolve_sheet(wb, sheet_name)
    if not cell_part:
        raise InvalidRangeError(ref, "missing cell address")

    if ":" in cell_part:
        start_part, _, end_part = cell_part.partition(":")
        r1, c1 = _parse_cell(ref, start_part)
        r2, c2 = _parse_cell(ref, end_part)
    else:
        r1, c1 = _parse_cell(ref, cell_part)
        r2, c2 = r1, c1

    return RangeRef(
        sheet=sheet,
        min_row=min(r1, r2),
        min_col=min(c1, c2),
        max_row=max(r1, r2),
        max_col=max(c1, c2),
    )


def parse_single_cell(wb: Workbook, ref: str) -> RangeRef:
    """Like parse_range but requires the reference to be exactly one cell."""
    rng = parse_range(wb, ref)
    if rng.cell_count != 1:
        raise InvalidRangeError(ref, "expected a single cell, got a range")
    return rng
