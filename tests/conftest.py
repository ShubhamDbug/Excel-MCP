import pytest
from openpyxl import Workbook

from excel_mcp.session import manager


@pytest.fixture(autouse=True)
def clean_sessions():
    """Each test starts with no open sessions."""
    manager._sessions.clear()
    yield
    manager._sessions.clear()


@pytest.fixture
def xlsx_path(tmp_path):
    """A saved workbook with sample data on two sheets."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["Name", "Age", "City"])
    ws.append(["Ana", 31, "Lisbon"])
    ws.append(["Bo", 25, "Oslo"])
    ws.append(["Cy", 40, "Lisbon"])
    wb.create_sheet("Empty")
    path = tmp_path / "sample.xlsx"
    wb.save(path)
    return str(path)


@pytest.fixture
def session_id(xlsx_path):
    """An open session on the sample workbook."""
    return manager.open(xlsx_path).session_id
