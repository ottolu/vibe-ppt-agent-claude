"""Table tools: add and update tables."""

from __future__ import annotations

from ppt_agent.tools.base import Tool, ToolResult


class AddTableTool(Tool):
    name = "add_table"
    description = "Add a table to a slide with specified data."
    input_schema = {
        "type": "object",
        "properties": {
            "slide_number": {"type": "integer", "description": "1-based slide number"},
            "left": {"type": "number", "description": "Left position in inches"},
            "top": {"type": "number", "description": "Top position in inches"},
            "width": {"type": "number", "description": "Width in inches"},
            "height": {"type": "number", "description": "Height in inches"},
            "headers": {
                "type": "array",
                "items": {"type": "string"},
                "description": "Column headers",
            },
            "rows": {
                "type": "array",
                "items": {
                    "type": "array",
                    "items": {"type": "string"},
                },
                "description": "Table data as 2D array of strings",
            },
            "header_color": {
                "type": "string",
                "description": "Header row background color as hex (optional)",
            },
        },
        "required": ["slide_number", "left", "top", "width", "height", "headers", "rows"],
    }
    mutates_ppt = True

    async def execute(self, input_data, session) -> ToolResult:
        if not session.has_active_ppt():
            return ToolResult.error("No presentation is currently open")

        from pptx.util import Inches, Pt

        handle = session.get_active_ppt()
        slide = handle.get_slide(input_data["slide_number"] - 1)
        if slide is None:
            return ToolResult.error(f"Invalid slide number {input_data['slide_number']}")

        headers = input_data["headers"]
        rows = input_data["rows"]
        n_rows = len(rows) + 1  # +1 for header
        n_cols = len(headers)

        table_shape = slide.shapes.add_table(
            n_rows, n_cols,
            Inches(input_data["left"]),
            Inches(input_data["top"]),
            Inches(input_data["width"]),
            Inches(input_data["height"]),
        )
        table = table_shape.table

        # Set headers
        for col_idx, header in enumerate(headers):
            cell = table.cell(0, col_idx)
            cell.text = header
            for paragraph in cell.text_frame.paragraphs:
                for run in paragraph.runs:
                    run.font.bold = True
                    run.font.size = Pt(11)

        # Set header background color
        if "header_color" in input_data:
            from ppt_agent.utils.color_utils import parse_color
            color = parse_color(input_data["header_color"])
            for col_idx in range(n_cols):
                cell = table.cell(0, col_idx)
                from pptx.oxml.ns import qn
                tcPr = cell._tc.get_or_add_tcPr()
                solidFill = tcPr.makeelement(qn("a:solidFill"), {})
                srgbClr = solidFill.makeelement(qn("a:srgbClr"), {"val": str(color)})
                solidFill.append(srgbClr)
                tcPr.append(solidFill)

        # Set data rows
        for row_idx, row_data in enumerate(rows):
            for col_idx, cell_text in enumerate(row_data):
                if col_idx < n_cols:
                    table.cell(row_idx + 1, col_idx).text = str(cell_text)

        handle.dirty = True
        handle.rebuild_index()
        return ToolResult.ok(
            f"Added {n_rows}×{n_cols} table [{table_shape.shape_id}] on slide {input_data['slide_number']}",
            summary=f"Added {n_rows}×{n_cols} table",
        )


class UpdateTableTool(Tool):
    name = "update_table"
    description = "Update specific cells in an existing table by shape_id."
    input_schema = {
        "type": "object",
        "properties": {
            "shape_id": {"type": "integer", "description": "Shape ID of the table"},
            "updates": {
                "type": "array",
                "items": {
                    "type": "object",
                    "properties": {
                        "row": {"type": "integer", "description": "0-based row index"},
                        "col": {"type": "integer", "description": "0-based column index"},
                        "text": {"type": "string", "description": "New cell text"},
                    },
                    "required": ["row", "col", "text"],
                },
                "description": "List of cell updates",
            },
        },
        "required": ["shape_id", "updates"],
    }
    mutates_ppt = True

    async def execute(self, input_data, session) -> ToolResult:
        if not session.has_active_ppt():
            return ToolResult.error("No presentation is currently open")

        handle = session.get_active_ppt()
        result = handle.get_shape(input_data["shape_id"])
        if result is None:
            return ToolResult.error(f"Shape {input_data['shape_id']} not found")

        slide_idx, shape = result
        if not shape.has_table:
            return ToolResult.error(f"Shape [{input_data['shape_id']}] is not a table")

        table = shape.table
        count = 0
        for update in input_data["updates"]:
            row, col = update["row"], update["col"]
            if 0 <= row < len(table.rows) and 0 <= col < len(table.columns):
                table.cell(row, col).text = str(update["text"])
                count += 1

        handle.dirty = True
        return ToolResult.ok(
            f"Updated {count} cell(s) in table [{input_data['shape_id']}]",
            summary=f"Updated {count} table cell(s)",
        )
