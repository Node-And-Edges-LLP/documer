"""Native, editable Excel charts that draw cells."""

from __future__ import annotations

from typing import Any

from openpyxl.chart import BarChart, LineChart
from openpyxl.chart.data_source import AxDataSource, NumDataSource, NumRef, StrRef
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.layout import Layout, ManualLayout
from openpyxl.chart.marker import Marker
from openpyxl.chart.series import Series, SeriesLabel
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.utils import get_column_letter, quote_sheetname

from ..themes import Theme

WIDE, HIGH = 18.0, 8.5  # centimetres
ROWS = 17  # rows of 15 points that cover HIGH


def make(sheet: Any, top: int, points: int, series: int, kind: str, code: str, theme: Theme) -> Any:
    """A chart of a block of cells: names in column A, one series in each next column.

    top is the row that holds the series names.
    """
    at = quote_sheetname(sheet.title)

    def cells(column: int) -> str:
        letter = get_column_letter(column)
        return f"{at}!${letter}${top + 1}:${letter}${top + points}"

    chart: Any = LineChart() if kind == "line" else BarChart()
    chart.width, chart.height, chart.roundedCorners = WIDE, HIGH, False
    labelled = points * series <= 12
    for index in range(series):
        colour = theme.series[index % len(theme.series)]
        letter = get_column_letter(index + 2)
        line = Series(
            idx=index,
            order=index,
            tx=SeriesLabel(strRef=StrRef(f"{at}!${letter}${top}")),
            cat=AxDataSource(strRef=StrRef(cells(1))),
            val=NumDataSource(numRef=NumRef(f=cells(index + 2))),
        )
        if kind == "line":
            line.smooth = False
            line.spPr = GraphicalProperties(ln=LineProperties(solidFill=colour, w=28575))
            line.marker = _marker(colour)
        else:
            line.invertIfNegative = False
            line.spPr = GraphicalProperties(solidFill=colour)
        chart.ser.append(line)
    if labelled:
        chart.dataLabels = DataLabelList(
            showVal=True, showSerName=False, showCatName=False, showLegendKey=False,
            showPercent=False, numFmt=code, dLblPos="t" if kind == "line" else "outEnd",
        )  # fmt: skip
    chart.legend = chart.legend if series > 1 else None
    if chart.legend:
        chart.legend.position = "t"
    names, values = chart.x_axis, chart.y_axis
    names.delete, values.delete = False, labelled
    names.tickLblPos = "low"  # clear of negative bars
    values.number_format, values.majorTickMark = code, "none"
    rule = LineProperties(solidFill=theme.rule)
    names.graphicalProperties = GraphicalProperties(ln=rule)
    if labelled:
        values.majorGridlines = None
    else:
        values.majorGridlines.spPr = GraphicalProperties(ln=rule)
        values.graphicalProperties = GraphicalProperties(ln=LineProperties(noFill=True))
    if kind != "line":
        chart.type = "bar" if kind == "bar" else "col"
        chart.gapWidth = 80 if series > 1 else 60
    if kind == "bar":
        names.scaling.orientation = "maxMin"  # first row at the top, as people read
        values.crosses = "max"
        if labelled:  # room for the label of the longest bar
            chart.layout = Layout(
                ManualLayout("outer", "edge", "edge", x=0.02, y=0.04, w=0.86, h=0.92)
            )
    return chart


def _marker(colour: str) -> Any:
    paint = GraphicalProperties(solidFill=colour, ln=LineProperties(solidFill=colour))
    return Marker(symbol="circle", size=7, spPr=paint)
