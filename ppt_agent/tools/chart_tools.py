"""Chart tools: native python-pptx charts and matplotlib image charts."""

from __future__ import annotations

from ppt_agent.tools.base import Tool, ToolResult


class AddNativeChartTool(Tool):
    name = "add_native_chart"
    description = "Add a native PowerPoint chart (editable in PowerPoint). Supports bar, column, line, pie, doughnut, scatter, area charts."
    input_schema = {
        "type": "object",
        "properties": {
            "slide_number": {"type": "integer", "description": "1-based slide number"},
            "chart_type": {
                "type": "string",
                "enum": ["column_clustered", "bar_clustered", "line", "pie", "doughnut", "scatter", "area"],
                "description": "Chart type",
            },
            "left": {"type": "number", "description": "Left position in inches"},
            "top": {"type": "number", "description": "Top position in inches"},
            "width": {"type": "number", "description": "Width in inches"},
            "height": {"type": "number", "description": "Height in inches"},
            "categories": {
                "type": "array",
                "items": {"type": "string"},
                "description": "Category labels (x-axis)",
            },
            "series": {
                "type": "array",
                "items": {
                    "type": "object",
                    "properties": {
                        "name": {"type": "string"},
                        "values": {"type": "array", "items": {"type": "number"}},
                    },
                    "required": ["name", "values"],
                },
                "description": "Data series",
            },
            "title": {"type": "string", "description": "Chart title (optional)"},
            "show_legend": {"type": "boolean", "description": "Show chart legend (default true for multi-series)"},
            "legend_position": {
                "type": "string",
                "enum": ["bottom", "left", "right", "top", "corner"],
                "description": "Legend position (default bottom)",
            },
            "show_data_labels": {"type": "boolean", "description": "Show data labels on chart elements"},
            "data_label_format": {
                "type": "string",
                "enum": ["value", "percentage", "category"],
                "description": "Data label format (default value)",
            },
            "axis_title_x": {"type": "string", "description": "X-axis title (optional)"},
            "axis_title_y": {"type": "string", "description": "Y-axis title (optional)"},
            "colors": {
                "type": "array",
                "items": {"type": "string"},
                "description": "Custom series colors as hex strings e.g. ['#FF0000', '#00FF00']",
            },
        },
        "required": ["slide_number", "chart_type", "left", "top", "width", "height", "categories", "series"],
    }
    mutates_ppt = True

    async def execute(self, input_data, session) -> ToolResult:
        if not session.has_active_ppt():
            return ToolResult.error("No presentation is currently open")

        from pptx.util import Inches
        from pptx.chart.data import CategoryChartData, XyChartData
        from pptx.enum.chart import XL_CHART_TYPE

        handle = session.get_active_ppt()
        slide = handle.get_slide(input_data["slide_number"] - 1)
        if slide is None:
            return ToolResult.error(f"Invalid slide number {input_data['slide_number']}")

        chart_type_map = {
            "column_clustered": XL_CHART_TYPE.COLUMN_CLUSTERED,
            "bar_clustered": XL_CHART_TYPE.BAR_CLUSTERED,
            "line": XL_CHART_TYPE.LINE,
            "pie": XL_CHART_TYPE.PIE,
            "doughnut": XL_CHART_TYPE.DOUGHNUT,
            "scatter": XL_CHART_TYPE.XY_SCATTER,
            "area": XL_CHART_TYPE.AREA,
        }

        xl_type = chart_type_map.get(input_data["chart_type"])
        if xl_type is None:
            return ToolResult.error(f"Unsupported chart type: {input_data['chart_type']}")

        categories = input_data["categories"]
        series_data = input_data["series"]

        if input_data["chart_type"] == "scatter":
            chart_data = XyChartData()
            for s in series_data:
                series = chart_data.add_series(s["name"])
                for i, val in enumerate(s["values"]):
                    x = float(categories[i]) if i < len(categories) else float(i)
                    series.add_data_point(x, val)
        else:
            chart_data = CategoryChartData()
            chart_data.categories = categories
            for s in series_data:
                chart_data.add_series(s["name"], s["values"])

        chart_frame = slide.shapes.add_chart(
            xl_type,
            Inches(input_data["left"]),
            Inches(input_data["top"]),
            Inches(input_data["width"]),
            Inches(input_data["height"]),
            chart_data,
        )

        if "title" in input_data:
            chart_frame.chart.has_title = True
            chart_frame.chart.chart_title.text_frame.text = input_data["title"]

        chart = chart_frame.chart

        # Legend
        if "show_legend" in input_data:
            chart.has_legend = input_data["show_legend"]
        if chart.has_legend and "legend_position" in input_data:
            from pptx.enum.chart import XL_LEGEND_POSITION
            legend_map = {
                "bottom": XL_LEGEND_POSITION.BOTTOM,
                "left": XL_LEGEND_POSITION.LEFT,
                "right": XL_LEGEND_POSITION.RIGHT,
                "top": XL_LEGEND_POSITION.TOP,
                "corner": XL_LEGEND_POSITION.CORNER,
            }
            chart.legend.position = legend_map.get(input_data["legend_position"], XL_LEGEND_POSITION.BOTTOM)
            chart.legend.include_in_layout = False

        # Data labels
        if input_data.get("show_data_labels"):
            label_format = input_data.get("data_label_format", "value")
            for plot in chart.plots:
                plot.has_data_labels = True
                data_labels = plot.data_labels
                if label_format == "value":
                    data_labels.show_value = True
                    data_labels.show_percentage = False
                    data_labels.show_category_name = False
                elif label_format == "percentage":
                    data_labels.show_value = False
                    data_labels.show_percentage = True
                    data_labels.show_category_name = False
                elif label_format == "category":
                    data_labels.show_value = False
                    data_labels.show_percentage = False
                    data_labels.show_category_name = True

        # Axis titles
        if "axis_title_x" in input_data and input_data["chart_type"] not in ("pie", "doughnut"):
            chart.category_axis.has_title = True
            chart.category_axis.axis_title.text_frame.text = input_data["axis_title_x"]
        if "axis_title_y" in input_data and input_data["chart_type"] not in ("pie", "doughnut"):
            chart.value_axis.has_title = True
            chart.value_axis.axis_title.text_frame.text = input_data["axis_title_y"]

        # Custom series colors
        if "colors" in input_data:
            from ppt_agent.utils.color_utils import parse_color
            colors = input_data["colors"]
            for idx, series in enumerate(chart.series):
                if idx < len(colors):
                    series.format.fill.solid()
                    series.format.fill.fore_color.rgb = parse_color(colors[idx])

        handle.dirty = True
        handle.rebuild_index()
        return ToolResult.ok(
            f"Added {input_data['chart_type']} chart [{chart_frame.shape_id}] on slide {input_data['slide_number']}",
            summary=f"Added {input_data['chart_type']} chart",
        )


class AddMatplotlibChartTool(Tool):
    name = "add_matplotlib_chart"
    description = "Add a chart rendered by matplotlib as an image. Use this for chart types not supported natively (waterfall, radar, heatmap, etc.) or when you need precise visual control."
    input_schema = {
        "type": "object",
        "properties": {
            "slide_number": {"type": "integer", "description": "1-based slide number"},
            "left": {"type": "number", "description": "Left position in inches"},
            "top": {"type": "number", "description": "Top position in inches"},
            "width": {"type": "number", "description": "Width in inches"},
            "height": {"type": "number", "description": "Height in inches"},
            "python_code": {
                "type": "string",
                "description": "Python code that uses matplotlib to create a chart. Must create a figure using plt or fig. The figure will be saved and inserted automatically. Do NOT call plt.show() or plt.savefig().",
            },
            "dpi": {"type": "integer", "description": "Resolution in DPI (default 150)"},
        },
        "required": ["slide_number", "left", "top", "width", "height", "python_code"],
    }
    mutates_ppt = True

    async def execute(self, input_data, session) -> ToolResult:
        if not session.has_active_ppt():
            return ToolResult.error("No presentation is currently open")

        import tempfile
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
        from pptx.util import Inches

        handle = session.get_active_ppt()
        slide = handle.get_slide(input_data["slide_number"] - 1)
        if slide is None:
            return ToolResult.error(f"Invalid slide number {input_data['slide_number']}")

        dpi = input_data.get("dpi", 150)

        # Execute the matplotlib code in a controlled namespace
        namespace = {"plt": plt, "matplotlib": matplotlib}
        try:
            exec(input_data["python_code"], namespace)
        except Exception as e:
            plt.close("all")
            return ToolResult.error(f"Matplotlib code execution failed: {e}")

        # Save the current figure
        fig = plt.gcf()
        with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as tmp:
            fig.savefig(tmp.name, dpi=dpi, bbox_inches="tight", transparent=True)
            tmp_path = tmp.name
        plt.close("all")

        slide.shapes.add_picture(
            tmp_path,
            Inches(input_data["left"]),
            Inches(input_data["top"]),
            Inches(input_data["width"]),
            Inches(input_data["height"]),
        )

        handle.dirty = True
        handle.rebuild_index()

        import os
        os.unlink(tmp_path)

        return ToolResult.ok(
            f"Added matplotlib chart image on slide {input_data['slide_number']}",
            summary="Added matplotlib chart as image",
        )
