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

MAX_ROW = 1_048_576
MAX_COL = 16_384

# Per-cell operations (formatting, clearing, replacing) materialize every cell
# in the range, so a whole-grid reference like 'A1:XFD1048576' would hang the
# server for hours and exhaust memory. Guard them with this cap.
MAX_CELLS_PER_OP = 100_000


@dataclass
class RangeRef:
    """A resolved, validated rectangular range on a specific worksheet."""

    sheet: Worksheet
    min_row: int
    min_col: int
    max_row: int
    max_col: int

    @property
    def local_a1(self) -> str:
        """Address without the sheet prefix, e.g. 'A1:C10'."""
        start = f"{get_column_letter(self.min_col)}{self.min_row}"
        end = f"{get_column_letter(self.max_col)}{self.max_row}"
        return start if start == end else f"{start}:{end}"

    @property
    def a1(self) -> str:
        return f"{self.sheet.title}!{self.local_a1}"

    @property
    def cell_count(self) -> int:
        return (self.max_row - self.min_row + 1) * (self.max_col - self.min_col + 1)

    def iter_rows(self):
        """Iterate the range's cells row by row (tuples of openpyxl cells)."""
        return self.sheet.iter_rows(
            min_row=self.min_row, max_row=self.max_row,
            min_col=self.min_col, max_col=self.max_col,
        )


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
    if row < 1 or row > MAX_ROW or col > MAX_COL:
        raise InvalidRangeError(ref, f"'{part}' is outside Excel's grid limits")
    return row, col


def parse_range(wb: Workbook, ref: str, default_sheet: str | None = None) -> RangeRef:
    """Parse and validate a reference string against a workbook.

    default_sheet is used when the reference itself carries no 'Sheet!' prefix;
    a prefix in the reference always wins.
    """
    sheet_name, cell_part = split_sheet_ref(ref)
    sheet = resolve_sheet(wb, sheet_name if sheet_name is not None else default_sheet)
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


def parse_single_cell(wb: Workbook, ref: str, default_sheet: str | None = None) -> RangeRef:
    """Like parse_range but requires the reference to be exactly one cell."""
    rng = parse_range(wb, ref, default_sheet)
    if rng.cell_count != 1:
        raise InvalidRangeError(ref, "expected a single cell, got a range")
    return rng


def ensure_max_cells(rng: RangeRef, cap: int = MAX_CELLS_PER_OP) -> None:
    """Reject ranges too large for a per-cell operation."""
    if rng.cell_count > cap:
        raise InvalidRangeError(
            rng.a1,
            f"{rng.cell_count:,} cells is above the {cap:,}-cell limit for this "
            "operation. Target just the used cells (see get_used_range) or split "
            "the range into smaller pieces",
        )
