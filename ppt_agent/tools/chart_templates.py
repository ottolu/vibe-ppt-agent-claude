"""Pre-built matplotlib chart templates for common chart types."""

from __future__ import annotations

import tempfile
from pathlib import Path

from ppt_agent.tools.base import Tool, ToolResult


class AddTemplateChartTool(Tool):
    name = "add_template_chart"
    description = "Add a pre-built chart from templates. Supports: waterfall, radar, heatmap, funnel, donut, horizontal_bar. These are rendered via matplotlib and inserted as images."
    input_schema = {
        "type": "object",
        "properties": {
            "slide_number": {"type": "integer", "description": "1-based slide number"},
            "chart_type": {
                "type": "string",
                "enum": ["waterfall", "radar", "heatmap", "funnel", "donut", "horizontal_bar"],
                "description": "Chart template type",
            },
            "left": {"type": "number", "description": "Left position in inches"},
            "top": {"type": "number", "description": "Top position in inches"},
            "width": {"type": "number", "description": "Width in inches"},
            "height": {"type": "number", "description": "Height in inches"},
            "title": {"type": "string", "description": "Chart title (optional)"},
            "categories": {
                "type": "array",
                "items": {"type": "string"},
                "description": "Category labels",
            },
            "values": {
                "type": "array",
                "items": {"type": "number"},
                "description": "Data values (single series)",
            },
            "series": {
                "type": "array",
                "items": {
                    "type": "object",
                    "properties": {
                        "name": {"type": "string"},
                        "values": {"type": "array", "items": {"type": "number"}},
                    },
                },
                "description": "Multiple data series (for radar, heatmap)",
            },
            "colors": {
                "type": "array",
                "items": {"type": "string"},
                "description": "Custom colors as hex strings (optional)",
            },
            "dark_mode": {
                "type": "boolean",
                "description": "Use dark background theme (default true)",
            },
        },
        "required": ["slide_number", "chart_type", "left", "top", "width", "height", "categories"],
    }
    mutates_ppt = True

    async def execute(self, input_data, session) -> ToolResult:
        if not session.has_active_ppt():
            return ToolResult.error("No presentation is currently open")

        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
        import numpy as np
        from pptx.util import Inches

        handle = session.get_active_ppt()
        slide = handle.get_slide(input_data["slide_number"] - 1)
        if slide is None:
            return ToolResult.error(f"Invalid slide number {input_data['slide_number']}")

        chart_type = input_data["chart_type"]
        categories = input_data["categories"]
        values = input_data.get("values", [])
        series = input_data.get("series", [])
        title = input_data.get("title", "")
        dark_mode = input_data.get("dark_mode", True)
        custom_colors = input_data.get("colors")

        # Default color palette
        if custom_colors:
            colors = custom_colors
        else:
            colors = ["#3B82F6", "#22C55E", "#F59E0B", "#EF4444", "#A855F7", "#06B6D4", "#F97316", "#EC4899"]

        try:
            if dark_mode:
                plt.style.use("dark_background")
                fig_bg = "#0F1B2D"
                ax_bg = "#0F1B2D"
                text_color = "#CBD5E1"
                grid_color = "#1E293B"
            else:
                plt.style.use("default")
                fig_bg = "white"
                ax_bg = "white"
                text_color = "#1E293B"
                grid_color = "#E2E8F0"

            fig, ax = plt.subplots(figsize=(8, 5))
            fig.patch.set_facecolor(fig_bg)
            ax.set_facecolor(ax_bg)

            if chart_type == "waterfall":
                _render_waterfall(ax, categories, values, colors, text_color, grid_color)
            elif chart_type == "radar":
                plt.close(fig)
                fig, ax = plt.subplots(figsize=(6, 6), subplot_kw=dict(polar=True))
                fig.patch.set_facecolor(fig_bg)
                ax.set_facecolor(ax_bg)
                _render_radar(ax, categories, values, series, colors, text_color)
            elif chart_type == "heatmap":
                _render_heatmap(fig, ax, categories, series, colors, text_color)
            elif chart_type == "funnel":
                _render_funnel(ax, categories, values, colors, text_color)
            elif chart_type == "donut":
                plt.close(fig)
                fig, ax = plt.subplots(figsize=(6, 6))
                fig.patch.set_facecolor(fig_bg)
                _render_donut(ax, categories, values, colors, text_color)
            elif chart_type == "horizontal_bar":
                _render_horizontal_bar(ax, categories, values, colors, text_color, grid_color)

            if title:
                fig.suptitle(title, color=text_color, fontsize=14, fontweight="bold", y=0.98)

            plt.tight_layout()

            with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as tmp:
                fig.savefig(tmp.name, dpi=200, bbox_inches="tight", facecolor=fig_bg)
                tmp_path = tmp.name
            plt.close("all")

            slide.shapes.add_picture(
                tmp_path,
                Inches(input_data["left"]),
                Inches(input_data["top"]),
                Inches(input_data["width"]),
                Inches(input_data["height"]),
            )

            import os
            os.unlink(tmp_path)

            handle.dirty = True
            handle.rebuild_index()
            return ToolResult.ok(
                f"Added {chart_type} chart on slide {input_data['slide_number']}",
                summary=f"Added {chart_type} chart",
            )

        except Exception as e:
            plt.close("all")
            return ToolResult.error(f"Chart rendering failed: {e}")


def _render_waterfall(ax, categories, values, colors, text_color, grid_color):
    import numpy as np

    n = len(values)
    cumulative = [0] * (n + 1)
    for i in range(n):
        cumulative[i + 1] = cumulative[i] + values[i]

    bar_colors = []
    for v in values:
        if v >= 0:
            bar_colors.append(colors[0])
        else:
            bar_colors.append(colors[3] if len(colors) > 3 else "#EF4444")

    # Add total bar
    categories = list(categories) + ["Total"]
    bottoms = cumulative[:-1] + [0]
    heights = values + [cumulative[-1]]
    bar_colors.append(colors[1] if len(colors) > 1 else "#22C55E")

    ax.bar(categories, heights, bottom=bottoms, color=bar_colors, width=0.6, edgecolor="none")

    # Value labels
    for i, (b, h) in enumerate(zip(bottoms, heights)):
        y = b + h / 2
        label = f"{h:+.0f}" if i < n else f"{h:.0f}"
        ax.text(i, y, label, ha="center", va="center", color="white", fontsize=9, fontweight="bold")

    ax.tick_params(colors=text_color)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color(grid_color)
    ax.spines["bottom"].set_color(grid_color)
    ax.yaxis.grid(True, color=grid_color, alpha=0.3)


def _render_radar(ax, categories, values, series, colors, text_color):
    import numpy as np

    n = len(categories)
    angles = np.linspace(0, 2 * np.pi, n, endpoint=False).tolist()
    angles += angles[:1]

    ax.set_theta_offset(np.pi / 2)
    ax.set_theta_direction(-1)
    ax.set_thetagrids(np.degrees(angles[:-1]), categories, color=text_color, fontsize=10)

    if series:
        for i, s in enumerate(series):
            vals = s["values"] + s["values"][:1]
            color = colors[i % len(colors)]
            ax.plot(angles, vals, "o-", linewidth=2, color=color, label=s.get("name", f"Series {i+1}"))
            ax.fill(angles, vals, alpha=0.15, color=color)
        ax.legend(loc="upper right", bbox_to_anchor=(1.3, 1.1), labelcolor=text_color)
    elif values:
        vals = values + values[:1]
        ax.plot(angles, vals, "o-", linewidth=2, color=colors[0])
        ax.fill(angles, vals, alpha=0.2, color=colors[0])

    ax.tick_params(colors=text_color)
    ax.grid(color=text_color, alpha=0.2)


def _render_heatmap(fig, ax, categories, series, colors, text_color):
    import numpy as np

    if not series:
        return

    row_labels = [s.get("name", f"Row {i}") for i, s in enumerate(series)]
    data = np.array([s["values"] for s in series])

    im = ax.imshow(data, cmap="YlOrRd", aspect="auto")
    fig.colorbar(im, ax=ax, shrink=0.8)

    ax.set_xticks(range(len(categories)))
    ax.set_xticklabels(categories, color=text_color, fontsize=9)
    ax.set_yticks(range(len(row_labels)))
    ax.set_yticklabels(row_labels, color=text_color, fontsize=9)

    # Add value annotations
    for i in range(len(row_labels)):
        for j in range(len(categories)):
            if j < len(series[i]["values"]):
                val = series[i]["values"][j]
                ax.text(j, i, f"{val:.0f}", ha="center", va="center",
                        color="white" if val > np.mean(data) else "black", fontsize=9)


def _render_funnel(ax, categories, values, colors, text_color):
    n = len(categories)
    max_val = max(values) if values else 1

    for i in range(n):
        width = values[i] / max_val
        color = colors[i % len(colors)]
        left = (1 - width) / 2
        ax.barh(n - i - 1, width, left=left, height=0.7, color=color, edgecolor="none")
        ax.text(0.5, n - i - 1, f"{categories[i]}  ({values[i]:,.0f})",
                ha="center", va="center", color="white", fontsize=11, fontweight="bold")

    ax.set_xlim(0, 1)
    ax.set_ylim(-0.5, n - 0.5)
    ax.axis("off")


def _render_donut(ax, categories, values, colors, text_color):
    chart_colors = [colors[i % len(colors)] for i in range(len(categories))]
    wedges, texts, autotexts = ax.pie(
        values, labels=categories, colors=chart_colors,
        autopct="%1.1f%%", pctdistance=0.8,
        wedgeprops=dict(width=0.4, edgecolor="none"),
        textprops=dict(color=text_color, fontsize=10),
    )
    for t in autotexts:
        t.set_color("white")
        t.set_fontsize(9)
    ax.set_aspect("equal")


def _render_horizontal_bar(ax, categories, values, colors, text_color, grid_color):
    y_pos = range(len(categories))
    bar_colors = [colors[i % len(colors)] for i in range(len(categories))]

    bars = ax.barh(y_pos, values, color=bar_colors, height=0.6, edgecolor="none")
    ax.set_yticks(y_pos)
    ax.set_yticklabels(categories, color=text_color, fontsize=10)
    ax.invert_yaxis()

    # Value labels
    for bar, val in zip(bars, values):
        ax.text(bar.get_width() + max(values) * 0.02, bar.get_y() + bar.get_height() / 2,
                f"{val:,.0f}", va="center", color=text_color, fontsize=10)

    ax.tick_params(colors=text_color)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color(grid_color)
    ax.spines["bottom"].set_color(grid_color)
    ax.xaxis.grid(True, color=grid_color, alpha=0.3)
