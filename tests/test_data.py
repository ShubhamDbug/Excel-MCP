import datetime

import pytest

from excel_mcp.errors import ExcelMCPError, InvalidRangeError, SheetNotFoundError
from excel_mcp.session import manager
from excel_mcp.tools.data import (
    append_rows,
    clear_range,
    get_used_range,
    read_cell,
    read_range,
    read_sheet,
    write_cell,
    write_range,
)


def test_read_cell(session_id):
    assert read_cell(session_id, "A2") == {"range": "Data!A2", "value": "Ana"}
    assert read_cell(session_id, "Data!B3")["value"] == 25


def test_read_cell_rejects_range(session_id):
    with pytest.raises(InvalidRangeError, match="single cell"):
        read_cell(session_id, "A1:B2")


def test_write_cell_and_formula(session_id):
    write_cell(session_id, "D1", "Total")
    write_cell(session_id, "D2", "=SUM(B2:B4)")
    ws = manager.get(session_id).workbook["Data"]
    assert ws["D1"].value == "Total"
    assert ws["D2"].value == "=SUM(B2:B4)"
    assert manager.get(session_id).dirty is True


def test_write_cell_null_clears(session_id):
    write_cell(session_id, "A2", None)
    assert read_cell(session_id, "A2")["value"] is None


def test_read_range_values(session_id):
    result = read_range(session_id, "Data!A1:C2")
    assert result["values"] == [["Name", "Age", "City"], ["Ana", 31, "Lisbon"]]
    assert result["truncated"] is False


def test_read_range_serializes_dates(session_id):
    ws = manager.get(session_id).workbook["Data"]
    ws["E1"] = datetime.datetime(2026, 7, 4, 10, 30)
    result = read_range(session_id, "E1")
    assert result["values"] == [["2026-07-04T10:30:00"]]


def test_read_range_pages_large_ranges(session_id):
    result = read_range(session_id, "Data!A1:E5000")
    assert result["truncated"] is True
    assert len(result["values"]) == 2000  # 10_000 cells / 5 cols
    assert result["next_range"] == "Data!A2001:E5000"
    # following the cursor pages through the rest: 2000 + 2000 + 1000 rows
    total_rows = len(result["values"])
    while result["truncated"]:
        result = read_range(session_id, result["next_range"])
        total_rows += len(result["values"])
    assert total_rows == 5000


def test_write_range(session_id):
    result = write_range(session_id, "Data!A6", [["Di", 29, "Rome"], ["Ed", 33, "Bern"]])
    assert result["written"] == "Data!A6:C7"
    assert read_cell(session_id, "B7")["value"] == 33


def test_write_range_rejects_empty(session_id):
    with pytest.raises(ExcelMCPError, match="non-empty"):
        write_range(session_id, "A1", [])


def test_read_sheet_records(session_id):
    result = read_sheet(session_id, "Data", first_row_is_header=True)
    assert result["records"][0] == {"Name": "Ana", "Age": 31, "City": "Lisbon"}
    assert len(result["records"]) == 3
    assert "values" not in result


def test_read_sheet_empty(session_id):
    result = read_sheet(session_id, "Empty")
    assert result["values"] == []


def test_read_sheet_unknown(session_id):
    with pytest.raises(SheetNotFoundError):
        read_sheet(session_id, "Missing")


def test_append_rows(session_id):
    result = append_rows(session_id, [["Di", 29, "Rome"]], sheet="Data")
    assert result["first_row"] == 5
    assert read_cell(session_id, "Data!A5")["value"] == "Di"


def test_append_rows_to_empty_sheet(session_id):
    append_rows(session_id, [["x", "y"]], sheet="Empty")
    assert read_cell(session_id, "Empty!A1")["value"] == "x"


def test_clear_range(session_id):
    clear_range(session_id, "Data!A2:C4")
    assert read_cell(session_id, "A2")["value"] is None
    assert read_cell(session_id, "A1")["value"] == "Name"


def test_get_used_range(session_id):
    result = get_used_range(session_id, "Data")
    assert result["used_range"] == "A1:C4"
    assert result["rows"] == 4


def test_quoted_sheet_name(session_id, tmp_path):
    from excel_mcp.tools.sheets import add_sheet

    add_sheet(session_id, "My Sheet")
    write_cell(session_id, "'My Sheet'!A1", 7)
    assert read_cell(session_id, "'My Sheet'!A1")["value"] == 7


def test_clear_range_whole_grid_rejected(session_id):
    with pytest.raises(ExcelMCPError, match="cell limit"):
        clear_range(session_id, "A1:XFD1048576")
