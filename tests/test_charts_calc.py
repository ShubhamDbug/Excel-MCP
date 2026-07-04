import sys

import pytest
from openpyxl import load_workbook
from openpyxl.chart import BarChart, PieChart, ScatterChart

from excel_mcp.errors import ExcelMCPError
from excel_mcp.session import manager
from excel_mcp.tools.calc import read_calculated_range, recalculate_workbook
from excel_mcp.tools.charts import add_chart, delete_chart, list_charts
from excel_mcp.tools.formulas import set_formula


def ws(session_id, name="Data"):
    return manager.get(session_id).workbook[name]


# --- charts -------------------------------------------------------------

def test_add_bar_chart(session_id):
    result = add_chart(
        session_id, "bar", "Data!B1:B4", categories_range="A2:A4",
        title="Ages", x_title="Person", y_title="Years",
    )
    assert result["chart_index"] == 0 and result["sheet"] == "Data"
    charts = ws(session_id)._charts
    assert len(charts) == 1
    assert isinstance(charts[0], BarChart) and charts[0].type == "col"
    assert manager.get(session_id).dirty is True


def test_add_chart_default_position(session_id):
    result = add_chart(session_id, "line", "Data!B1:B4")
    assert result["anchor"] == "D1"  # two columns right of B, at the data's top row


def test_add_chart_explicit_position_other_sheet(session_id):
    result = add_chart(session_id, "bar", "Data!B1:B4", position="Empty!C3")
    assert result["sheet"] == "Empty" and result["anchor"] == "C3"
    assert len(manager.get(session_id).workbook["Empty"]._charts) == 1


def test_pie_chart_single_column_enforced(session_id):
    with pytest.raises(ExcelMCPError, match="one value column"):
        add_chart(session_id, "pie", "Data!B1:C4")
    add_chart(session_id, "pie", "Data!B1:B4", categories_range="A2:A4")
    assert isinstance(ws(session_id)._charts[0], PieChart)


def test_scatter_needs_categories(session_id):
    with pytest.raises(ExcelMCPError, match="x-values"):
        add_chart(session_id, "scatter", "Data!B1:B4")
    add_chart(session_id, "scatter", "Data!B1:C4", categories_range="B2:B4")
    chart = ws(session_id)._charts[0]
    assert isinstance(chart, ScatterChart)
    assert len(chart.series) == 2  # one y-series per data column


def test_unknown_chart_type(session_id):
    with pytest.raises(ExcelMCPError, match="Unknown chart_type"):
        add_chart(session_id, "donut", "Data!B1:B4")


def test_list_charts(session_id):
    add_chart(session_id, "bar", "Data!B1:B4", title="Ages", position="E2")
    add_chart(session_id, "line", "Data!C1:C4")
    listing = list_charts(session_id, sheet="Data")
    assert listing["count"] == 2
    assert listing["charts"][0] == {
        "index": 0, "type": "bar", "title": "Ages", "anchor": "E2",
    }
    assert listing["charts"][1]["type"] == "line"
    assert listing["charts"][1]["title"] is None


def test_delete_chart(session_id):
    add_chart(session_id, "bar", "Data!B1:B4")
    add_chart(session_id, "pie", "Data!B1:B4")
    result = delete_chart(session_id, 0, sheet="Data")
    assert result["type"] == "bar" and result["remaining"] == 1
    assert list_charts(session_id, sheet="Data")["charts"][0]["type"] == "pie"


def test_delete_chart_bad_index(session_id):
    with pytest.raises(ExcelMCPError, match="no charts"):
        delete_chart(session_id, 0, sheet="Data")


def test_chart_survives_save_and_reload(session_id, tmp_path):
    add_chart(
        session_id, "bar", "Data!B1:B4", categories_range="A2:A4", title="Ages",
    )
    out = tmp_path / "charted.xlsx"
    manager.save(manager.get(session_id).session_id, str(out))
    wb = load_workbook(out)
    assert len(wb["Data"]._charts) == 1


# --- COM recalc bridge --------------------------------------------------

def _excel_available() -> bool:
    if sys.platform != "win32":
        return False
    try:
        import winreg

        winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "Excel.Application")
        import win32com.client  # noqa: F401
        return True
    except (OSError, ImportError):
        return False


requires_excel = pytest.mark.skipif(
    not _excel_available(), reason="needs desktop Excel + pywin32 on Windows"
)


def test_read_calculated_before_recalc_hints(session_id):
    set_formula(session_id, "Data!D2", "=B2*2")
    manager.save(session_id)
    result = read_calculated_range(session_id, "Data!D2")
    assert result["values"] == [[None]]  # never calculated
    assert "recalculate_workbook" in result["hint"]


@requires_excel
def test_recalculate_and_read_values(session_id):
    set_formula(session_id, "Data!B5", "=SUM(B2:B4)")
    recalculate_workbook(session_id)  # auto-saves first
    result = read_calculated_range(session_id, "Data!B2:B5")
    assert [row[0] for row in result["values"]] == [31, 25, 40, 96]
    assert "hint" not in result
    # the live session still holds the formula, not the number
    assert ws(session_id)["B5"].value == "=SUM(B2:B4)"
