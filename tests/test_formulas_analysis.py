import pytest

from excel_mcp.errors import ExcelMCPError
from excel_mcp.session import manager
from excel_mcp.tools.analysis import (
    add_data_validation,
    remove_duplicates,
    set_auto_filter,
    sort_range,
)
from excel_mcp.tools.data import read_range, write_range
from excel_mcp.tools.formulas import (
    define_named_range,
    delete_named_range,
    fill_formula,
    get_formula,
    list_named_ranges,
    set_formula,
)


def ws(session_id, name="Data"):
    return manager.get(session_id).workbook[name]


# --- formulas ---------------------------------------------------------------

def test_set_formula_adds_equals(session_id):
    result = set_formula(session_id, "Data!D2", "B2*2")
    assert result["formula"] == "=B2*2"
    assert ws(session_id)["D2"].value == "=B2*2"


def test_set_formula_rejects_empty(session_id):
    with pytest.raises(ExcelMCPError, match="empty"):
        set_formula(session_id, "D2", "   ")


def test_get_formula_roundtrip(session_id):
    set_formula(session_id, "Data!D2", "=SUM(B2:B4)")
    info = get_formula(session_id, "Data!D2")
    assert info["formula"] == "=SUM(B2:B4)" and info["is_formula"] is True
    plain = get_formula(session_id, "Data!A2")  # holds 'Ana'
    assert plain["formula"] is None and plain["is_formula"] is False


def test_fill_formula_translates_relative_refs(session_id):
    fill_formula(session_id, "Data!D2:D4", "=B2*2")
    assert ws(session_id)["D2"].value == "=B2*2"
    assert ws(session_id)["D3"].value == "=B3*2"
    assert ws(session_id)["D4"].value == "=B4*2"


def test_fill_formula_pins_absolute_refs(session_id):
    fill_formula(session_id, "Data!D2:E3", "=$B$2+B2")
    assert ws(session_id)["D3"].value == "=$B$2+B3"
    assert ws(session_id)["E2"].value == "=$B$2+C2"


def test_fill_formula_whole_grid_rejected(session_id):
    with pytest.raises(ExcelMCPError, match="cell limit"):
        fill_formula(session_id, "A1:XFD1048576", "=1")


def test_named_range_lifecycle(session_id):
    result = define_named_range(session_id, "People", "Data!A1:C4")
    assert result["refers_to"] == "'Data'!$A$1:$C$4"
    listing = list_named_ranges(session_id)
    assert listing["count"] == 1
    assert listing["named_ranges"][0]["name"] == "People"
    delete_named_range(session_id, "People")
    assert list_named_ranges(session_id)["count"] == 0


def test_named_range_duplicate_case_insensitive(session_id):
    define_named_range(session_id, "People", "Data!A1:C4")
    with pytest.raises(ExcelMCPError, match="already exists"):
        define_named_range(session_id, "PEOPLE", "Data!A1:A4")


def test_named_range_invalid_names(session_id):
    with pytest.raises(ExcelMCPError, match="Invalid name"):
        define_named_range(session_id, "my range", "A1:C4")
    with pytest.raises(ExcelMCPError, match="cell references"):
        define_named_range(session_id, "A1", "A1:C4")


def test_delete_missing_named_range(session_id):
    with pytest.raises(ExcelMCPError, match="No named range"):
        delete_named_range(session_id, "Ghost")


# --- data validation --------------------------------------------------------

def dv_list(session_id):
    return ws(session_id).data_validations.dataValidation


def test_validation_dropdown(session_id):
    add_data_validation(
        session_id, "Data!C2:C10", "list", options=["Lisbon", "Oslo"],
        error_message="Pick a city",
    )
    dvs = dv_list(session_id)
    assert len(dvs) == 1
    assert dvs[0].type == "list" and dvs[0].formula1 == '"Lisbon,Oslo"'
    assert dvs[0].error == "Pick a city" and dvs[0].showErrorMessage is True


def test_validation_dropdown_rejects_commas(session_id):
    with pytest.raises(ExcelMCPError, match="commas"):
        add_data_validation(session_id, "C2", "list", options=["a,b"])


def test_validation_whole_between(session_id):
    add_data_validation(
        session_id, "Data!B2:B10", "whole", operator="between", values=[18, 99],
    )
    dv = dv_list(session_id)[0]
    assert dv.type == "whole" and dv.formula1 == "18" and dv.formula2 == "99"


def test_validation_date_iso_conversion(session_id):
    add_data_validation(
        session_id, "D2", "date", operator="greaterThan", values=["2026-01-31"],
    )
    assert dv_list(session_id)[0].formula1 == "DATE(2026,1,31)"


def test_validation_bad_inputs(session_id):
    with pytest.raises(ExcelMCPError, match="Unknown validation_type"):
        add_data_validation(session_id, "A1", "color")
    with pytest.raises(ExcelMCPError, match="needs operator"):
        add_data_validation(session_id, "A1", "whole")
    with pytest.raises(ExcelMCPError, match="exactly 2"):
        add_data_validation(session_id, "A1", "whole", operator="between", values=[1])
    with pytest.raises(ExcelMCPError, match="needs the formula"):
        add_data_validation(session_id, "A1", "custom")
    with pytest.raises(ExcelMCPError, match="numeric"):
        add_data_validation(
            session_id, "A1", "whole", operator="equal", values=["abc"],
        )


# --- sort -------------------------------------------------------------------

def test_sort_range_ascending_with_header(session_id):
    sort_range(session_id, "Data!A1:C4", by_column="B", has_header=True)
    values = read_range(session_id, "Data!A1:C4")["values"]
    assert values[0] == ["Name", "Age", "City"]  # header kept in place
    assert [row[0] for row in values[1:]] == ["Bo", "Ana", "Cy"]  # 25, 31, 40


def test_sort_range_descending(session_id):
    sort_range(session_id, "Data!A2:C4", by_column="B", descending=True)
    ages = [row[1] for row in read_range(session_id, "Data!A2:C4")["values"]]
    assert ages == [40, 31, 25]


def test_sort_blanks_always_last(session_id):
    write_range(session_id, "Data!A5", [["Dee", None, "Rome"]])
    sort_range(session_id, "Data!A2:C5", by_column="B", descending=True)
    names = [row[0] for row in read_range(session_id, "Data!A2:A5")["values"]]
    assert names == ["Cy", "Ana", "Bo", "Dee"]  # blank key sorts last


def test_sort_mixed_types_numbers_before_text(session_id):
    write_range(session_id, "Data!B2", [["young"]])  # Ana's age becomes text
    sort_range(session_id, "Data!A2:C4", by_column="B")
    key_col = [row[0] for row in read_range(session_id, "Data!B2:B4")["values"]]
    assert key_col == [25, 40, "young"]


def test_sort_by_column_outside_range(session_id):
    with pytest.raises(ExcelMCPError, match="outside the range"):
        sort_range(session_id, "Data!A1:C4", by_column="F")


# --- auto filter ------------------------------------------------------------

def test_auto_filter_set_and_remove(session_id):
    result = set_auto_filter(session_id, "Data!A1:C4")
    assert result["auto_filter"] == "Data!A1:C4"
    assert ws(session_id).auto_filter.ref == "A1:C4"
    set_auto_filter(session_id, sheet="Data", remove=True)
    assert ws(session_id).auto_filter.ref is None


def test_auto_filter_defaults_to_used_range(session_id):
    result = set_auto_filter(session_id, sheet="Data")
    assert result["auto_filter"] == "Data!A1:C4"


# --- remove duplicates ------------------------------------------------------

def test_remove_duplicates_whole_rows(session_id):
    write_range(session_id, "Data!A5", [["Ana", 31, "Lisbon"], ["Ed", 22, "Rome"]])
    result = remove_duplicates(session_id, "Data!A2:C6")
    assert result["removed"] == 1 and result["remaining"] == 4
    values = read_range(session_id, "Data!A2:C6")["values"]
    assert [row[0] for row in values] == ["Ana", "Bo", "Cy", "Ed", None]
    assert values[4] == [None, None, None]  # freed row cleared


def test_remove_duplicates_by_column_case_insensitive(session_id):
    write_range(session_id, "Data!A5", [["ANA", 99, "Porto"]])
    result = remove_duplicates(session_id, "Data!A2:C5", columns=["A"])
    assert result["removed"] == 1
    names = [row[0] for row in read_range(session_id, "Data!A2:A5")["values"]]
    assert names == ["Ana", "Bo", "Cy", None]


def test_remove_duplicates_keeps_header(session_id):
    write_range(session_id, "Data!A5", [["BO", 25, "OSLO"]])  # dup of row 3
    result = remove_duplicates(session_id, "Data!A1:C5", has_header=True)
    assert result["removed"] == 1
    values = read_range(session_id, "Data!A1:C5")["values"]
    assert values[0] == ["Name", "Age", "City"]  # header untouched
    assert [row[0] for row in values[1:]] == ["Ana", "Bo", "Cy", None]


def test_remove_duplicates_column_outside_range(session_id):
    with pytest.raises(ExcelMCPError, match="outside the range"):
        remove_duplicates(session_id, "Data!A2:C4", columns=["F"])
