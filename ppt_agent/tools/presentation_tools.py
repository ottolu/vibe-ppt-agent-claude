"""Presentation-level tools: create, open, save."""

from __future__ import annotations

from pathlib import Path

from ppt_agent.tools.base import Tool, ToolResult
from ppt_agent.core.ppt_repr import generate_outline


class CreatePresentationTool(Tool):
    name = "create_presentation"
    description = "Create a new blank presentation. Optionally specify width/height in inches."
    input_schema = {
        "type": "object",
        "properties": {
            "width_inches": {
                "type": "number",
                "description": "Slide width in inches (default 13.33)",
            },
            "height_inches": {
                "type": "number",
                "description": "Slide height in inches (default 7.5)",
            },
        },
        "required": [],
    }

    async def execute(self, input_data, session) -> ToolResult:
        from pptx.util import Inches

        handle = session.new_ppt()
        # Default to 16:9 widescreen
        w = input_data.get("width_inches", 13.333)
        h = input_data.get("height_inches", 7.5)
        handle.prs.slide_width = Inches(w)
        handle.prs.slide_height = Inches(h)
        outline = generate_outline(handle.prs)
        return ToolResult.ok(
            f"Created new blank presentation.\n{outline}",
            summary="Created new blank presentation",
        )


class OpenPresentationTool(Tool):
    name = "open_presentation"
    description = "Open an existing .pptx file for viewing or editing."
    input_schema = {
        "type": "object",
        "properties": {
            "path": {
                "type": "string",
                "description": "Path to the .pptx file",
            },
        },
        "required": ["path"],
    }

    async def execute(self, input_data, session) -> ToolResult:
        path = Path(input_data["path"])
        if not path.exists():
            return ToolResult.error(f"File not found: {path}")
        if not path.suffix.lower() == ".pptx":
            return ToolResult.error(f"Not a .pptx file: {path}")
        handle = session.open_ppt(path)
        outline = generate_outline(handle.prs)
        return ToolResult.ok(
            f"Opened {path.name} ({handle.slide_count} slides)\n{outline}",
            summary=f"Opened {path.name} ({handle.slide_count} slides)",
        )


class SavePresentationTool(Tool):
    name = "save_presentation"
    description = "Save the current presentation to a file."
    input_schema = {
        "type": "object",
        "properties": {
            "path": {
                "type": "string",
                "description": "Output file path. If omitted, saves to the original location.",
            },
        },
        "required": [],
    }

    async def execute(self, input_data, session) -> ToolResult:
        if not session.has_active_ppt():
            return ToolResult.error("No presentation is currently open")
        path = input_data.get("path")
        save_path = session.save(Path(path) if path else None)
        return ToolResult.ok(
            f"Saved to {save_path}",
            summary=f"Saved to {save_path}",
        )
