"""Native, editable charts built from traced values."""

from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass, field
from typing import Any

from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import (
    XL_CHART_TYPE,
    XL_LABEL_POSITION,
    XL_LEGEND_POSITION,
    XL_MARKER_STYLE,
    XL_TICK_LABEL_POSITION,
)
from pptx.util import Inches, Pt

from ..data import Table
from ..themes import Theme
from ..values import Format, Text, Value, money_format

KINDS = {
    "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
    "bar": XL_CHART_TYPE.BAR_CLUSTERED,
    "line": XL_CHART_TYPE.LINE_MARKERS,
}
FORMATS = {
    "num": "#,##0",
    "pct": "0%",
    "usd": "$#,##0",
    "usd_k": '$#,##0.0,"K"',
    "usd_m": '$#,##0.0,,"M"',
    "usd_b": '$#,##0.0,,,"B"',
}


def number_format(fmt: Format) -> str:
    """The Excel number format for a name in FORMATS or for ("€", "M", 1)."""
    if not isinstance(fmt, tuple):
        return FORMATS[fmt]
    symbol, unit, places = money_format(fmt)
    symbol = symbol.replace('"', "")
    decimals = f".{'0' * places}" if places else ""
    scaled = "," * (0, 1, 2, 3)[("", "K", "M", "B").index(unit)]
    return f'"{symbol}"#,##0{decimals}{scaled}' + (f'"{unit}"' if unit else "")


@dataclass
class ChartData:
    categories: list[str]
    series: dict[str, list[Any]]
    labels: list[str] = field(default_factory=list)  # typed text that needs checking

    @property
    def sources(self) -> set[str]:
        values = [v for column in self.series.values() for v in column]
        return {s for v in values if isinstance(v, Value) for s in v.sources}


def collect(data: Any, x: str | None, y: str | list[str] | None) -> ChartData:
    """Accept a Table with x and y columns, {label: value}, or {series: {label: value}}."""
    if isinstance(data, Table):
        if x is None or y is None:
            raise ValueError(f"Give x= and y= column names from {data.columns}")
        names = [y] if isinstance(y, str) else list(y)
        series = {}
        for name in names:
            column = data.column(name)
            for cell in column:
                if isinstance(cell, Text) and cell.strip():
                    raise ValueError(f"{cell.origin} is {str(cell)!r}, not a number")
            series[name] = [cell if isinstance(cell, Value) else None for cell in column]
        if x not in data.columns:
            raise KeyError(f"{data.name} has no column {x!r}. Columns: {data.columns}")
        categories = data.raw(x)
        return ChartData(categories, series)
    if not isinstance(data, Mapping) or not data:
        raise TypeError("Chart data must be a Table, {label: value} or {series: {label: value}}")
    nested = all(isinstance(item, Mapping) for item in data.values())
    groups = data if nested else {"Value": data}
    categories = list(dict.fromkeys(label for group in groups.values() for label in group))
    series = {str(n): [group.get(c) for c in categories] for n, group in groups.items()}
    typed = [label for label in [*groups, *categories] if not isinstance(label, Text)]
    return ChartData([str(c) for c in categories], series, [str(t) for t in typed])


def _number(value: Any) -> float | None:
    return None if value is None else float(value)


def add_chart(
    slide: Any, data: ChartData, kind: str, fmt: Format, theme: Theme, box: tuple, alt: str
) -> Any:
    code = number_format(fmt)
    chart_data = CategoryChartData(number_format=code)
    chart_data.categories = data.categories
    for name, column in data.series.items():
        chart_data.add_series(name, [_number(value) for value in column])
    frame = slide.shapes.add_chart(KINDS[kind], *(Inches(side) for side in box), chart_data)
    frame._element.nvGraphicFramePr.cNvPr.set("descr", alt)
    chart = frame.chart
    chart.has_title = False
    chart.font.size, chart.font.name = Pt(12), theme.font
    chart.font.color.rgb = RGBColor.from_string(theme.muted)

    several = len(data.series) > 1
    chart.has_legend = several
    if several:
        chart.legend.position = XL_LEGEND_POSITION.TOP
        chart.legend.include_in_layout = False

    plot = chart.plots[0]
    # Label every point when there is room, otherwise use an axis with gridlines
    count = len(data.series) * len(data.categories)
    room = box[3] / 0.35 if kind == "bar" else box[2] / 0.8
    labelled = count <= min(room, 16)
    plot.has_data_labels = labelled
    if labelled:
        labels = plot.data_labels
        labels.number_format, labels.number_format_is_linked = code, False
        labels.font.size, labels.font.name = Pt(12), theme.font
        labels.font.color.rgb = RGBColor.from_string(theme.ink)
        labels.position = (
            XL_LABEL_POSITION.ABOVE if kind == "line" else XL_LABEL_POSITION.OUTSIDE_END
        )
    if kind != "line":
        plot.gap_width, plot.overlap = (80 if several else 60), (0 if several else 100)

    for index, series in enumerate(plot.series):
        colour = RGBColor.from_string(theme.series[index % len(theme.series)])
        if kind == "line":
            series.smooth = False
            series.format.line.color.rgb, series.format.line.width = colour, Pt(2.25)
            series.marker.style, series.marker.size = XL_MARKER_STYLE.CIRCLE, 7
            series.marker.format.fill.solid()
            series.marker.format.fill.fore_color.rgb = colour
            series.marker.format.line.color.rgb = colour
        else:
            series.invert_if_negative = False
            series.format.fill.solid()
            series.format.fill.fore_color.rgb = colour

    rule = RGBColor.from_string(theme.rule)
    value_axis, category_axis = chart.value_axis, chart.category_axis
    value_axis.visible = value_axis.has_major_gridlines = not labelled
    if not labelled:
        value_axis.major_gridlines.format.line.color.rgb = rule
        value_axis.format.line.fill.background()
        value_axis.tick_labels.number_format = code
        value_axis.tick_labels.number_format_is_linked = False
    category_axis.format.line.color.rgb = rule
    category_axis.has_major_gridlines = False
    category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW  # clear of negative bars
    if kind == "bar":
        category_axis.reverse_order = True  # first row at the top, as people read
    # Without this, PowerPoint may treat labels like 2024 as dates and reorder them
    for auto in category_axis._element.findall(
        "{http://schemas.openxmlformats.org/drawingml/2006/chart}auto"
    ):
        auto.set("val", "0")
    return frame
