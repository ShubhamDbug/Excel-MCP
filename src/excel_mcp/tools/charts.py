"""Chart tools: create, list, and delete embedded charts."""

from openpyxl.chart import (
    AreaChart,
    BarChart,
    LineChart,
    PieChart,
    Reference,
    ScatterChart,
    Series,
)
from openpyxl.utils import get_column_letter

from ..app import mcp
from ..errors import ExcelMCPError
from ..ranges import MAX_COL, parse_range, parse_single_cell, resolve_sheet
from ..session import manager

CHART_TYPES = ("bar", "bar_horizontal", "line", "pie", "scatter", "area")


def _make_chart(chart_type: str):
    if chart_type == "bar":
        chart = BarChart()
        chart.type = "col"
    elif chart_type == "bar_horizontal":
        chart = BarChart()
        chart.type = "bar"
    elif chart_type == "line":
        chart = LineChart()
    elif chart_type == "pie":
        chart = PieChart()
    elif chart_type == "scatter":
        chart = ScatterChart()
    elif chart_type == "area":
        chart = AreaChart()
    else:
        raise ExcelMCPError(
            f"Unknown chart_type '{chart_type}'. Options: {', '.join(CHART_TYPES)}"
        )
    return chart


def _reference(rng) -> Reference:
    return Reference(
        rng.sheet,
        min_col=rng.min_col, min_row=rng.min_row,
        max_col=rng.max_col, max_row=rng.max_row,
    )


def _friendly_type(chart) -> str:
    if isinstance(chart, BarChart):
        return "bar_horizontal" if chart.type == "bar" else "bar"
    return {
        LineChart: "line", PieChart: "pie",
        ScatterChart: "scatter", AreaChart: "area",
    }.get(type(chart), type(chart).__name__)


def _title_text(chart) -> str | None:
    try:
        paragraphs = chart.title.tx.rich.p
        text = "".join(run.t or "" for p in paragraphs for run in (p.r or []))
        return text or None
    except AttributeError:
        return None


def _anchor_cell(chart) -> str | None:
    anchor = chart.anchor
    if isinstance(anchor, str):
        return anchor
    try:
        marker = anchor._from
        return f"{get_column_letter(marker.col + 1)}{marker.row + 1}"
    except AttributeError:
        return None


@mcp.tool()
def add_chart(
    session_id: str,
    chart_type: str,
    data_range: str,
    categories_range: str | None = None,
    position: str | None = None,
    title: str | None = None,
    x_title: str | None = None,
    y_title: str | None = None,
    data_includes_headers: bool = True,
    width_cm: float | None = None,
    height_cm: float | None = None,
) -> dict:
    """Embed a chart in a sheet.

    chart_type: bar, bar_horizontal, line, pie, scatter, area.
    data_range holds the value column(s); with data_includes_headers=true
    (default) the first row provides the series names. categories_range is the
    label column/row for the axis (or the slice labels for pie). For scatter,
    categories_range is required and supplies the shared x-values (no header);
    each data_range column becomes one y-series.

    position is the cell of the chart's top-left corner (e.g. 'E2'); it
    defaults to two columns right of the data. Data and chart may be on
    different sheets ('Summary!E2'). width_cm/height_cm default to 15 x 7.5.
    """
    if chart_type not in CHART_TYPES:
        raise ExcelMCPError(
            f"Unknown chart_type '{chart_type}'. Options: {', '.join(CHART_TYPES)}"
        )
    session = manager.get(session_id)
    data = parse_range(session.workbook, data_range)
    cats = (
        parse_range(session.workbook, categories_range, default_sheet=data.sheet.title)
        if categories_range else None
    )

    n_value_cols = data.max_col - data.min_col + 1
    if chart_type == "pie" and n_value_cols > 1:
        raise ExcelMCPError(
            "Pie charts take one value column; give a single-column data_range "
            "and put the slice labels in categories_range."
        )
    if chart_type == "scatter" and cats is None:
        raise ExcelMCPError(
            "Scatter charts need categories_range as the x-values column."
        )

    chart = _make_chart(chart_type)
    if chart_type == "scatter":
        xvalues = _reference(cats)
        for col in range(data.min_col, data.max_col + 1):
            values = Reference(
                data.sheet, min_col=col, max_col=col,
                min_row=data.min_row, max_row=data.max_row,
            )
            chart.series.append(
                Series(values, xvalues, title_from_data=data_includes_headers)
            )
    else:
        chart.add_data(_reference(data), titles_from_data=data_includes_headers)
        if cats is not None:
            chart.set_categories(_reference(cats))

    if title:
        chart.title = title
    if x_title and hasattr(chart, "x_axis"):
        chart.x_axis.title = x_title
    if y_title and hasattr(chart, "y_axis"):
        chart.y_axis.title = y_title
    if width_cm:
        chart.width = width_cm
    if height_cm:
        chart.height = height_cm

    if position is None:
        anchor_col = min(data.max_col + 2, MAX_COL)
        anchor = f"{get_column_letter(anchor_col)}{data.min_row}"
        target_sheet = data.sheet
    else:
        pos = parse_single_cell(session.workbook, position, default_sheet=data.sheet.title)
        anchor = pos.local_a1
        target_sheet = pos.sheet

    target_sheet.add_chart(chart, anchor)
    session.dirty = True
    return {
        "chart_index": len(target_sheet._charts) - 1,
        "type": chart_type,
        "anchor": anchor,
        "sheet": target_sheet.title,
    }


@mcp.tool()
def list_charts(session_id: str, sheet: str | None = None) -> dict:
    """List the charts embedded in a sheet, with the index used by delete_chart."""
    wb = manager.get(session_id).workbook
    ws = resolve_sheet(wb, sheet)
    charts = [
        {
            "index": i,
            "type": _friendly_type(chart),
            "title": _title_text(chart),
            "anchor": _anchor_cell(chart),
        }
        for i, chart in enumerate(ws._charts)
    ]
    return {"sheet": ws.title, "charts": charts, "count": len(charts)}


@mcp.tool()
def delete_chart(session_id: str, chart_index: int, sheet: str | None = None) -> dict:
    """Delete a chart by its index (see list_charts). The data is unaffected."""
    session = manager.get(session_id)
    ws = resolve_sheet(session.workbook, sheet)
    if not 0 <= chart_index < len(ws._charts):
        valid = f"0-{len(ws._charts) - 1}" if ws._charts else "none (sheet has no charts)"
        raise ExcelMCPError(
            f"No chart at index {chart_index} on '{ws.title}'. Valid indices: {valid}"
        )
    removed = ws._charts.pop(chart_index)
    session.dirty = True
    return {
        "deleted_index": chart_index,
        "type": _friendly_type(removed),
        "remaining": len(ws._charts),
    }
