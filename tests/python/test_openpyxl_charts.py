"""Charts from elixcee.openpyxl (and Vm.add_sheet_chart), reopened with openpyxl."""

from __future__ import annotations

import io
import tempfile
import os
import zipfile

import openpyxl as real

import elixcee
import elixcee.openpyxl as openpyxl
from elixcee.openpyxl.chart import (
    AreaChart,
    BarChart,
    DoughnutChart,
    LineChart,
    PieChart,
    RadarChart,
    Reference,
    ScatterChart,
    Series,
)

KINDS = [BarChart, LineChart, AreaChart, PieChart, DoughnutChart, ScatterChart, RadarChart]


def saved(wb: openpyxl.Workbook) -> bytes:
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def main() -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "My Data"
    ws.append(["cat", "s1", "s2"])
    for i in range(1, 5):
        ws.append([f"c{i}", i, i * 2])
    data = Reference(ws, min_col=2, min_row=1, max_col=3, max_row=5)
    labels = Reference(ws, min_col=1, min_row=2, max_row=5)
    for index, kind in enumerate(KINDS):
        chart = kind()
        chart.title = kind.__name__
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(labels)
        chart.x_axis.title = "X"
        chart.y_axis.title = "Y"
        if kind is BarChart:
            chart.type = "bar"
            chart.grouping = "stacked"
        ws.add_chart(chart, f"E{index * 20 + 1}")

    first = saved(wb)
    for content in (first, saved(wb)):  # saving twice must not duplicate charts
        charts = real.load_workbook(io.BytesIO(content))["My Data"]._charts
        assert [type(c).__name__ for c in charts] == [k.__name__ for k in KINDS]
        assert [len(c.series) for c in charts] == [2] * len(KINDS)
    bar = real.load_workbook(io.BytesIO(first))["My Data"]._charts[0]
    assert bar.barDir == "bar" and bar.grouping == "stacked" and bar.overlap == 100
    assert bar.series[0].val.numRef.f == "'My Data'!$B$2:$B$5"
    assert bar.series[0].tx.strRef.f == "'My Data'!$B$1"

    # A loaded file keeps its charts and gets the new one; the row anchor
    # follows an inserted row.
    loaded = openpyxl.load_workbook(io.BytesIO(first))
    sheet = loaded.active
    scatter = ScatterChart()
    scatter.series.append(
        Series(
            Reference(sheet, min_col=3, min_row=1, max_row=5),
            Reference(sheet, min_col=2, min_row=2, max_row=5),
            title_from_data=True,
        )
    )
    scatter.legend = None
    loaded.active.add_chart(scatter, "M2")
    charts = real.load_workbook(io.BytesIO(saved(loaded))).active._charts
    assert len(charts) == len(KINDS) + 1

    vm = elixcee.Vm()
    vm.set_range("A1:B3", [["a", 1], ["b", 2], ["c", 3]])
    name = vm.active_sheet()
    vm.add_sheet_chart("line", [{"values": f"{name}!$B$1:$B$3", "title": "n"}], cell="D2")
    vm.insert_rows(1, 2)
    out = io.BytesIO()
    openpyxl.Workbook(_vm=vm).save(out)
    with zipfile.ZipFile(out) as archive:
        drawing = archive.read("xl/drawings/drawing1.xml").decode()
    assert "<xdr:row>3</xdr:row>" in drawing, drawing
    for bad in (dict(chart_type="gantt", series=[{"values": "A1"}]), dict(chart_type="bar", series=[])):
        try:
            vm.add_sheet_chart(**bad)
        except ValueError:
            pass
        else:
            raise AssertionError(bad)

    print("openpyxl charts: ok")


def check_styled_and_combined_charts() -> None:
    """Chart types, series styles and a second axis survive a round trip."""
    from elixcee.openpyxl.chart import BarChart, BubbleChart, LineChart, StockChart, Series, Reference
    from elixcee.openpyxl.chart.series import DataPoint
    from elixcee.openpyxl.chart.trendline import Trendline

    wb = openpyxl.Workbook()
    ws = wb.active
    for row in [["x", "a", "b", "c"], [1, 2, 3, 4], [2, 4, 5, 6], [3, 6, 7, 8]]:
        ws.append(row)

    def data(chart, last):
        chart.add_data(Reference(ws, min_col=2, max_col=last, min_row=1, max_row=4), titles_from_data=True)

    bar = BarChart()
    data(bar, 2)
    bar.y_axis.scaling.max = 50
    bar.y_axis.majorGridlines = None
    line = LineChart()
    data(line, 3)
    line.y_axis.axId = 200
    point = DataPoint(idx=1)
    point.graphicalProperties.solidFill = "00FF00"
    bar.series[0].dPt.append(point)
    bar.series[0].trendline = Trendline("linear")
    ws.add_chart(bar + line, "F2")
    bubble = BubbleChart()
    bubble.series.append(Series(Reference(ws, min_col=2, min_row=2, max_row=4),
                                Reference(ws, min_col=1, min_row=2, max_row=4),
                                zvalues=Reference(ws, min_col=3, min_row=2, max_row=4)))
    ws.add_chart(bubble, "F20")
    stock = StockChart()
    data(stock, 4)
    ws.add_chart(stock, "F40")
    with tempfile.TemporaryDirectory() as directory:
        path = os.path.join(directory, "c.xlsx")
        wb.save(path)
        with zipfile.ZipFile(path) as archive:
            parts = [archive.read(n).decode() for n in sorted(archive.namelist())
                     if n.startswith("xl/charts/chart") and n.endswith(".xml")]
    combo = next(p for p in parts if "<c:barChart>" in p)
    for text in ["<c:lineChart>", '<c:max val="50"/>', '<c:crosses val="max"/>',
                 '<c:trendlineType val="linear"/>', "00FF00"]:
        assert text in combo, text
    assert any("<c:bubbleSize>" in p for p in parts)
    assert any("<c:stockChart>" in p and "<c:hiLowLines/>" in p for p in parts)


if __name__ == "__main__":
    main()
    check_styled_and_combined_charts()
