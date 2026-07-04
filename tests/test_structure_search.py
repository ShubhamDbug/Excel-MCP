import pytest

from excel_mcp.errors import ExcelMCPError
from excel_mcp.tools.data import read_cell, read_range
from excel_mcp.tools.search import find_in_workbook, replace_in_range
from excel_mcp.tools.structure import (
    delete_columns,
    delete_rows,
    insert_columns,
    insert_rows,
)


def test_insert_rows_shifts_down(session_id):
    insert_rows(session_id, 2, count=2, sheet="Data")
    assert read_cell(session_id, "Data!A2")["value"] is None
    assert read_cell(session_id, "Data!A4")["value"] == "Ana"


def test_delete_rows_shifts_up(session_id):
    delete_rows(session_id, 2, sheet="Data")
    assert read_cell(session_id, "Data!A2")["value"] == "Bo"


def test_insert_columns_by_letter(session_id):
    insert_columns(session_id, "B", sheet="Data")
    assert read_range(session_id, "Data!A1:D1")["values"] == [
        ["Name", None, "Age", "City"]
    ]


def test_delete_columns_by_index(session_id):
    delete_columns(session_id, 2, sheet="Data")
    assert read_range(session_id, "Data!A1:B1")["values"] == [["Name", "City"]]


def test_invalid_column_rejected(session_id):
    with pytest.raises(ExcelMCPError, match="Invalid column"):
        insert_columns(session_id, "B2", sheet="Data")


def test_find_across_workbook(session_id):
    result = find_in_workbook(session_id, "Lisbon")
    assert result["count"] == 2
    assert result["matches"][0]["cell"] == "Data!C2"


def test_find_scoped_and_case(session_id):
    assert find_in_workbook(session_id, "lisbon", sheet="Empty")["count"] == 0
    assert find_in_workbook(session_id, "lisbon", match_case=True)["count"] == 0
    assert find_in_workbook(session_id, "lisbon")["count"] == 2


def test_find_regex(session_id):
    result = find_in_workbook(session_id, r"^\w{2}$", regex=True)
    values = {m["value"] for m in result["matches"]}
    assert values == {"Bo", "Cy", "25", "31", "40"}


def test_find_bad_regex(session_id):
    with pytest.raises(ExcelMCPError, match="Invalid regex"):
        find_in_workbook(session_id, "(", regex=True)


def test_replace_in_range(session_id):
    result = replace_in_range(session_id, "Data!A1:C4", "Lisbon", "Porto")
    assert result["cells_changed"] == 2
    assert read_cell(session_id, "Data!C2")["value"] == "Porto"


def test_replace_skips_numbers_and_formulas(session_id):
    from excel_mcp.tools.data import write_cell

    write_cell(session_id, "Data!D1", "=SUM(B2:B4)")
    result = replace_in_range(session_id, "Data!A1:D4", "4", "9")
    assert result["cells_changed"] == 0  # '40' is a number, formula untouched
    assert read_cell(session_id, "Data!B4")["value"] == 40
    assert read_cell(session_id, "Data!D1")["value"] == "=SUM(B2:B4)"


def test_replace_whole_grid_rejected(session_id):
    with pytest.raises(ExcelMCPError, match="cell limit"):
        replace_in_range(session_id, "A1:XFD1048576", "a", "b")
