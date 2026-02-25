"""Slide-level tools: add, delete, reorder, inspect."""

from __future__ import annotations

from ppt_agent.tools.base import Tool, ToolResult
from ppt_agent.core.ppt_repr import generate_slide_detail, generate_outline


class AddSlideTool(Tool):
    name = "add_slide"
    description = "Add a new slide. Specify layout index (0-based) from the slide master. Common layouts: 0=Title Slide, 1=Title and Content, 5=Blank, 6=Blank."
    input_schema = {
        "type": "object",
        "properties": {
            "layout_index": {
                "type": "integer",
                "description": "Layout index from slide master (default 6 = Blank)",
            },
            "position": {
                "type": "integer",
                "description": "Insert position (0-based). If omitted, appends at end.",
            },
        },
        "required": [],
    }
    mutates_ppt = True

    async def execute(self, input_data, session) -> ToolResult:
        if not session.has_active_ppt():
            return ToolResult.error("No presentation is currently open")

        handle = session.get_active_ppt()
        prs = handle.prs
        layout_idx = input_data.get("layout_index", 6)

        layouts = prs.slide_layouts
        if layout_idx >= len(layouts):
            layout_idx = len(layouts) - 1

        layout = layouts[layout_idx]
        slide = prs.slides.add_slide(layout)

        # Move slide to position if specified
        position = input_data.get("position")
        if position is not None:
            _move_slide(prs, len(prs.slides) - 1, position)

        handle.dirty = True
        handle.rebuild_index()

        slide_idx = list(prs.slides).index(slide)
        detail = generate_slide_detail(slide, slide_idx)
        return ToolResult.ok(
            f"Added slide at position {slide_idx + 1} with layout '{layout.name}'\n{detail}",
            summary=f"Added slide {slide_idx + 1} (layout: {layout.name})",
        )


class DeleteSlideTool(Tool):
    name = "delete_slide"
    description = "Delete a slide by its 1-based slide number."
    input_schema = {
        "type": "object",
        "properties": {
            "slide_number": {
                "type": "integer",
                "description": "1-based slide number to delete",
            },
        },
        "required": ["slide_number"],
    }
    mutates_ppt = True

    async def execute(self, input_data, session) -> ToolResult:
        if not session.has_active_ppt():
            return ToolResult.error("No presentation is currently open")

        handle = session.get_active_ppt()
        prs = handle.prs
        slide_num = input_data["slide_number"]
        slide_idx = slide_num - 1

        slides = list(prs.slides)
        if slide_idx < 0 or slide_idx >= len(slides):
            return ToolResult.error(f"Invalid slide number {slide_num}. Presentation has {len(slides)} slides.")

        # Delete slide via lxml
        from ppt_agent.utils.lxml_helpers import delete_slide
        delete_slide(prs, slide_idx)

        handle.dirty = True
        handle.rebuild_index()
        return ToolResult.ok(
            f"Deleted slide {slide_num}. Presentation now has {len(prs.slides)} slides.",
            summary=f"Deleted slide {slide_num}",
        )


class ReorderSlidesTool(Tool):
    name = "reorder_slides"
    description = "Reorder slides by specifying the new order as a list of 1-based slide numbers."
    input_schema = {
        "type": "object",
        "properties": {
            "new_order": {
                "type": "array",
                "items": {"type": "integer"},
                "description": "New order as list of 1-based slide numbers, e.g. [3, 1, 2]",
            },
        },
        "required": ["new_order"],
    }
    mutates_ppt = True

    async def execute(self, input_data, session) -> ToolResult:
        if not session.has_active_ppt():
            return ToolResult.error("No presentation is currently open")

        handle = session.get_active_ppt()
        prs = handle.prs
        new_order = input_data["new_order"]
        slide_count = len(prs.slides)

        # Validate
        expected = sorted(range(1, slide_count + 1))
        if sorted(new_order) != expected:
            return ToolResult.error(
                f"new_order must be a permutation of [1..{slide_count}], got {new_order}"
            )

        from ppt_agent.utils.lxml_helpers import reorder_slides
        reorder_slides(prs, [n - 1 for n in new_order])

        handle.dirty = True
        handle.rebuild_index()
        outline = generate_outline(prs)
        return ToolResult.ok(
            f"Reordered slides to {new_order}\n{outline}",
            summary=f"Reordered slides to {new_order}",
        )


class InspectSlideTool(Tool):
    name = "inspect_slide"
    description = "Get detailed information about a specific slide, including all shapes with their IDs, positions, and content. Use this before editing a slide."
    input_schema = {
        "type": "object",
        "properties": {
            "slide_number": {
                "type": "integer",
                "description": "1-based slide number to inspect",
            },
        },
        "required": ["slide_number"],
    }

    async def execute(self, input_data, session) -> ToolResult:
        if not session.has_active_ppt():
            return ToolResult.error("No presentation is currently open")

        handle = session.get_active_ppt()
        slide_num = input_data["slide_number"]
        slide_idx = slide_num - 1
        slide = handle.get_slide(slide_idx)

        if slide is None:
            return ToolResult.error(
                f"Invalid slide number {slide_num}. Presentation has {handle.slide_count} slides."
            )

        detail = generate_slide_detail(slide, slide_idx)
        return ToolResult.ok(detail, summary=f"Inspected slide {slide_num}")


def _move_slide(prs, from_idx: int, to_idx: int):
    """Move a slide from one position to another using lxml."""
    from ppt_agent.utils.lxml_helpers import move_slide
    move_slide(prs, from_idx, to_idx)
