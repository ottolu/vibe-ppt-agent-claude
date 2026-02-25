"""Tests for chart tools: native charts, chart enhancements, matplotlib, templates."""

from __future__ import annotations

from ppt_agent.core.session import SessionState
from ppt_agent.tools.presentation_tools import CreatePresentationTool
from ppt_agent.tools.slide_tools import AddSlideTool
from ppt_agent.tools.chart_tools import AddNativeChartTool, AddMatplotlibChartTool
from ppt_agent.tools.chart_templates import AddTemplateChartTool


async def _make_session():
    session = SessionState()
    await CreatePresentationTool().execute({}, session)
    await AddSlideTool().execute({"layout_index": 6}, session)
    return session


_BASE_CHART = {
    "slide_number": 1,
    "left": 1.0, "top": 1.0, "width": 6.0, "height": 4.0,
    "categories": ["A", "B", "C"],
    "series": [{"name": "S1", "values": [10, 20, 30]}],
}


class TestNativeChartTypes:
    async def test_column_clustered(self):
        session = await _make_session()
        r = await AddNativeChartTool().execute({**_BASE_CHART, "chart_type": "column_clustered"}, session)
        assert r.success

    async def test_bar_clustered(self):
        session = await _make_session()
        r = await AddNativeChartTool().execute({**_BASE_CHART, "chart_type": "bar_clustered"}, session)
        assert r.success

    async def test_line(self):
        session = await _make_session()
        r = await AddNativeChartTool().execute({**_BASE_CHART, "chart_type": "line"}, session)
        assert r.success

    async def test_pie(self):
        session = await _make_session()
        r = await AddNativeChartTool().execute({**_BASE_CHART, "chart_type": "pie"}, session)
        assert r.success

    async def test_doughnut(self):
        session = await _make_session()
        r = await AddNativeChartTool().execute({**_BASE_CHART, "chart_type": "doughnut"}, session)
        assert r.success

    async def test_scatter(self):
        session = await _make_session()
        r = await AddNativeChartTool().execute({
            "slide_number": 1,
            "chart_type": "scatter",
            "left": 1.0, "top": 1.0, "width": 6.0, "height": 4.0,
            "categories": ["1", "2", "3"],
            "series": [{"name": "S1", "values": [10, 20, 30]}],
        }, session)
        assert r.success

    async def test_area(self):
        session = await _make_session()
        r = await AddNativeChartTool().execute({**_BASE_CHART, "chart_type": "area"}, session)
        assert r.success

    async def test_with_title(self):
        session = await _make_session()
        r = await AddNativeChartTool().execute({
            **_BASE_CHART,
            "chart_type": "column_clustered",
            "title": "My Chart",
        }, session)
        assert r.success

    async def test_invalid_slide(self):
        session = await _make_session()
        r = await AddNativeChartTool().execute({
            **_BASE_CHART,
            "slide_number": 99,
            "chart_type": "column_clustered",
        }, session)
        assert r.is_error


class TestChartLegend:
    async def test_show_legend(self):
        session = await _make_session()
        r = await AddNativeChartTool().execute({
            **_BASE_CHART,
            "chart_type": "column_clustered",
            "show_legend": True,
        }, session)
        assert r.success

    async def test_hide_legend(self):
        session = await _make_session()
        r = await AddNativeChartTool().execute({
            **_BASE_CHART,
            "chart_type": "column_clustered",
            "show_legend": False,
        }, session)
        assert r.success

    async def test_legend_position(self):
        for pos in ["bottom", "left", "right", "top", "corner"]:
            session = await _make_session()
            r = await AddNativeChartTool().execute({
                **_BASE_CHART,
                "chart_type": "column_clustered",
                "show_legend": True,
                "legend_position": pos,
            }, session)
            assert r.success, f"Failed for legend position: {pos}"


class TestDataLabels:
    async def test_show_value_labels(self):
        session = await _make_session()
        r = await AddNativeChartTool().execute({
            **_BASE_CHART,
            "chart_type": "column_clustered",
            "show_data_labels": True,
            "data_label_format": "value",
        }, session)
        assert r.success

    async def test_show_percentage_labels(self):
        session = await _make_session()
        r = await AddNativeChartTool().execute({
            **_BASE_CHART,
            "chart_type": "pie",
            "show_data_labels": True,
            "data_label_format": "percentage",
        }, session)
        assert r.success

    async def test_show_category_labels(self):
        session = await _make_session()
        r = await AddNativeChartTool().execute({
            **_BASE_CHART,
            "chart_type": "pie",
            "show_data_labels": True,
            "data_label_format": "category",
        }, session)
        assert r.success


class TestAxisTitles:
    async def test_x_axis_title(self):
        session = await _make_session()
        r = await AddNativeChartTool().execute({
            **_BASE_CHART,
            "chart_type": "column_clustered",
            "axis_title_x": "Categories",
        }, session)
        assert r.success

    async def test_y_axis_title(self):
        session = await _make_session()
        r = await AddNativeChartTool().execute({
            **_BASE_CHART,
            "chart_type": "line",
            "axis_title_y": "Values",
        }, session)
        assert r.success

    async def test_both_axis_titles(self):
        session = await _make_session()
        r = await AddNativeChartTool().execute({
            **_BASE_CHART,
            "chart_type": "column_clustered",
            "axis_title_x": "X Axis",
            "axis_title_y": "Y Axis",
        }, session)
        assert r.success


class TestCustomColors:
    async def test_single_series_color(self):
        session = await _make_session()
        r = await AddNativeChartTool().execute({
            **_BASE_CHART,
            "chart_type": "column_clustered",
            "colors": ["#FF0000"],
        }, session)
        assert r.success

    async def test_multi_series_colors(self):
        session = await _make_session()
        r = await AddNativeChartTool().execute({
            "slide_number": 1,
            "chart_type": "column_clustered",
            "left": 1.0, "top": 1.0, "width": 6.0, "height": 4.0,
            "categories": ["A", "B", "C"],
            "series": [
                {"name": "S1", "values": [10, 20, 30]},
                {"name": "S2", "values": [15, 25, 35]},
            ],
            "colors": ["#FF0000", "#00FF00"],
        }, session)
        assert r.success


class TestMatplotlibChart:
    async def test_basic_matplotlib(self):
        session = await _make_session()
        r = await AddMatplotlibChartTool().execute({
            "slide_number": 1,
            "left": 1.0, "top": 1.0, "width": 6.0, "height": 4.0,
            "python_code": "plt.bar(['A', 'B', 'C'], [10, 20, 30])",
        }, session)
        assert r.success

    async def test_matplotlib_error(self):
        session = await _make_session()
        r = await AddMatplotlibChartTool().execute({
            "slide_number": 1,
            "left": 1.0, "top": 1.0, "width": 6.0, "height": 4.0,
            "python_code": "raise ValueError('test error')",
        }, session)
        assert r.is_error

    async def test_invalid_slide(self):
        session = await _make_session()
        r = await AddMatplotlibChartTool().execute({
            "slide_number": 99,
            "left": 1.0, "top": 1.0, "width": 6.0, "height": 4.0,
            "python_code": "plt.bar(['A'], [1])",
        }, session)
        assert r.is_error


class TestTemplateChart:
    async def test_waterfall(self):
        session = await _make_session()
        r = await AddTemplateChartTool().execute({
            "slide_number": 1,
            "chart_type": "waterfall",
            "left": 1.0, "top": 1.0, "width": 6.0, "height": 4.0,
            "categories": ["Start", "A", "B", "C", "End"],
            "values": [100, 20, -15, 30, 135],
        }, session)
        assert r.success

    async def test_radar(self):
        session = await _make_session()
        r = await AddTemplateChartTool().execute({
            "slide_number": 1,
            "chart_type": "radar",
            "left": 1.0, "top": 1.0, "width": 6.0, "height": 4.0,
            "categories": ["Speed", "Power", "Range", "Defense", "Magic"],
            "values": [80, 60, 90, 70, 85],
        }, session)
        assert r.success
