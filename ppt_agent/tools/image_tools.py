"""Image tools: add/replace images on slides."""

from __future__ import annotations

from pathlib import Path

from ppt_agent.tools.base import Tool, ToolResult


class AddImageTool(Tool):
    name = "add_image"
    description = "Add an image to a slide from a local file path."
    input_schema = {
        "type": "object",
        "properties": {
            "slide_number": {"type": "integer", "description": "1-based slide number"},
            "image_path": {"type": "string", "description": "Path to the image file (png, jpg, svg, etc.)"},
            "left": {"type": "number", "description": "Left position in inches"},
            "top": {"type": "number", "description": "Top position in inches"},
            "width": {"type": "number", "description": "Width in inches (optional — if omitted, uses original aspect ratio with given height)"},
            "height": {"type": "number", "description": "Height in inches (optional — if omitted, uses original aspect ratio with given width)"},
        },
        "required": ["slide_number", "image_path", "left", "top"],
    }
    mutates_ppt = True

    async def execute(self, input_data, session) -> ToolResult:
        if not session.has_active_ppt():
            return ToolResult.error("No presentation is currently open")

        from pptx.util import Inches

        handle = session.get_active_ppt()
        slide = handle.get_slide(input_data["slide_number"] - 1)
        if slide is None:
            return ToolResult.error(f"Invalid slide number {input_data['slide_number']}")

        img_path = Path(input_data["image_path"])
        if not img_path.exists():
            return ToolResult.error(f"Image file not found: {img_path}")

        left = Inches(input_data["left"])
        top = Inches(input_data["top"])
        width = Inches(input_data["width"]) if "width" in input_data else None
        height = Inches(input_data["height"]) if "height" in input_data else None

        pic = slide.shapes.add_picture(str(img_path), left, top, width, height)

        handle.dirty = True
        handle.rebuild_index()
        return ToolResult.ok(
            f"Added image [{pic.shape_id}] on slide {input_data['slide_number']} from {img_path.name}",
            summary=f"Added image [{pic.shape_id}] ({img_path.name})",
        )
