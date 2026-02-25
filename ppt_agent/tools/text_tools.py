"""Text manipulation tools: set_shape_text, add_textbox, find_replace."""

from __future__ import annotations

from ppt_agent.tools.base import Tool, ToolResult


class SetShapeTextTool(Tool):
    name = "set_shape_text"
    description = "Set the text content of an existing shape by shape_id. Supports setting text with optional formatting (font_size, bold, italic, color)."
    input_schema = {
        "type": "object",
        "properties": {
            "shape_id": {
                "type": "integer",
                "description": "The shape ID (shown in brackets in inspect_slide output)",
            },
            "text": {
                "type": "string",
                "description": "The new text content. Use \\n for line breaks.",
            },
            "font_size": {
                "type": "number",
                "description": "Font size in points (optional)",
            },
            "bold": {
                "type": "boolean",
                "description": "Bold text (optional)",
            },
            "italic": {
                "type": "boolean",
                "description": "Italic text (optional)",
            },
            "color": {
                "type": "string",
                "description": "Text color as hex string e.g. '#FF0000' (optional)",
            },
            "font_name": {
                "type": "string",
                "description": "Font name e.g. 'Arial' (optional)",
            },
            "alignment": {
                "type": "string",
                "enum": ["left", "center", "right"],
                "description": "Text alignment (optional)",
            },
            "underline": {
                "type": "boolean",
                "description": "Underline text (optional)",
            },
            "strikethrough": {
                "type": "boolean",
                "description": "Strikethrough text (optional)",
            },
        },
        "required": ["shape_id", "text"],
    }
    mutates_ppt = True

    async def execute(self, input_data, session) -> ToolResult:
        if not session.has_active_ppt():
            return ToolResult.error("No presentation is currently open")

        handle = session.get_active_ppt()
        shape_id = input_data["shape_id"]
        result = handle.get_shape(shape_id)
        if result is None:
            return ToolResult.error(f"Shape with id {shape_id} not found")

        slide_idx, shape = result
        if not shape.has_text_frame:
            return ToolResult.error(f"Shape [{shape_id}] does not have a text frame")

        from pptx.util import Pt
        from pptx.dml.color import RGBColor
        from pptx.enum.text import PP_ALIGN

        tf = shape.text_frame
        tf.clear()
        text = input_data["text"]

        paragraphs = text.split("\n")
        for i, para_text in enumerate(paragraphs):
            if i == 0:
                p = tf.paragraphs[0]
            else:
                p = tf.add_paragraph()

            run = p.add_run()
            run.text = para_text

            # Apply formatting
            font = run.font
            if "font_size" in input_data:
                font.size = Pt(input_data["font_size"])
            if "bold" in input_data:
                font.bold = input_data["bold"]
            if "italic" in input_data:
                font.italic = input_data["italic"]
            if "color" in input_data:
                from ppt_agent.utils.color_utils import parse_color
                font.color.rgb = parse_color(input_data["color"])
            if "font_name" in input_data:
                font.name = input_data["font_name"]
            if "underline" in input_data:
                font.underline = input_data["underline"]
            if "strikethrough" in input_data:
                self._apply_strikethrough(run, input_data["strikethrough"])

            # Alignment
            alignment = input_data.get("alignment")
            if alignment:
                align_map = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
                p.alignment = align_map.get(alignment, PP_ALIGN.LEFT)

        handle.dirty = True
        return ToolResult.ok(
            f"Set text on shape [{shape_id}] (slide {slide_idx + 1}): \"{text[:100]}\"",
            summary=f"Set text on shape [{shape_id}]",
        )

    @staticmethod
    def _apply_strikethrough(run, strike: bool):
        from pptx.oxml.ns import qn
        rPr = run._r.get_or_add_rPr()
        rPr.set("strike", "sngStrike" if strike else "noStrike")


class AddTextboxTool(Tool):
    name = "add_textbox"
    description = "Add a new textbox to a slide with specified position, size, and text."
    input_schema = {
        "type": "object",
        "properties": {
            "slide_number": {
                "type": "integer",
                "description": "1-based slide number",
            },
            "left": {
                "type": "number",
                "description": "Left position in inches",
            },
            "top": {
                "type": "number",
                "description": "Top position in inches",
            },
            "width": {
                "type": "number",
                "description": "Width in inches",
            },
            "height": {
                "type": "number",
                "description": "Height in inches",
            },
            "text": {
                "type": "string",
                "description": "Text content",
            },
            "font_size": {
                "type": "number",
                "description": "Font size in points (optional)",
            },
            "bold": {
                "type": "boolean",
                "description": "Bold text (optional)",
            },
            "color": {
                "type": "string",
                "description": "Text color as hex e.g. '#333333' (optional)",
            },
            "font_name": {
                "type": "string",
                "description": "Font name (optional)",
            },
            "alignment": {
                "type": "string",
                "enum": ["left", "center", "right"],
                "description": "Text alignment (optional)",
            },
            "underline": {
                "type": "boolean",
                "description": "Underline text (optional)",
            },
            "strikethrough": {
                "type": "boolean",
                "description": "Strikethrough text (optional)",
            },
        },
        "required": ["slide_number", "left", "top", "width", "height", "text"],
    }
    mutates_ppt = True

    async def execute(self, input_data, session) -> ToolResult:
        if not session.has_active_ppt():
            return ToolResult.error("No presentation is currently open")

        from pptx.util import Inches, Pt
        from pptx.enum.text import PP_ALIGN

        handle = session.get_active_ppt()
        slide = handle.get_slide(input_data["slide_number"] - 1)
        if slide is None:
            return ToolResult.error(f"Invalid slide number {input_data['slide_number']}")

        txBox = slide.shapes.add_textbox(
            Inches(input_data["left"]),
            Inches(input_data["top"]),
            Inches(input_data["width"]),
            Inches(input_data["height"]),
        )
        tf = txBox.text_frame
        tf.word_wrap = True

        paragraphs = input_data["text"].split("\n")
        for i, para_text in enumerate(paragraphs):
            if i == 0:
                p = tf.paragraphs[0]
            else:
                p = tf.add_paragraph()
            run = p.add_run()
            run.text = para_text

            font = run.font
            if "font_size" in input_data:
                font.size = Pt(input_data["font_size"])
            if "bold" in input_data:
                font.bold = input_data["bold"]
            if "color" in input_data:
                from ppt_agent.utils.color_utils import parse_color
                font.color.rgb = parse_color(input_data["color"])
            if "font_name" in input_data:
                font.name = input_data["font_name"]
            if "underline" in input_data:
                font.underline = input_data["underline"]
            if "strikethrough" in input_data:
                from pptx.oxml.ns import qn
                rPr = run._r.get_or_add_rPr()
                rPr.set("strike", "sngStrike" if input_data["strikethrough"] else "noStrike")

            alignment = input_data.get("alignment")
            if alignment:
                align_map = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
                p.alignment = align_map.get(alignment, PP_ALIGN.LEFT)

        handle.dirty = True
        handle.rebuild_index()
        return ToolResult.ok(
            f"Added textbox [{txBox.shape_id}] on slide {input_data['slide_number']}",
            summary=f"Added textbox [{txBox.shape_id}] on slide {input_data['slide_number']}",
        )


class FindReplaceTool(Tool):
    name = "find_replace"
    description = "Find and replace text across all slides or a specific slide."
    input_schema = {
        "type": "object",
        "properties": {
            "find": {
                "type": "string",
                "description": "Text to find",
            },
            "replace": {
                "type": "string",
                "description": "Replacement text",
            },
            "slide_number": {
                "type": "integer",
                "description": "Limit to a specific slide (1-based). If omitted, searches all slides.",
            },
        },
        "required": ["find", "replace"],
    }
    mutates_ppt = True

    async def execute(self, input_data, session) -> ToolResult:
        if not session.has_active_ppt():
            return ToolResult.error("No presentation is currently open")

        handle = session.get_active_ppt()
        find_text = input_data["find"]
        replace_text = input_data["replace"]
        slide_num = input_data.get("slide_number")

        count = 0
        slides = list(handle.prs.slides)
        if slide_num:
            idx = slide_num - 1
            if 0 <= idx < len(slides):
                slides = [slides[idx]]
            else:
                return ToolResult.error(f"Invalid slide number {slide_num}")

        for slide in slides:
            for shape in slide.shapes:
                if shape.has_text_frame:
                    for paragraph in shape.text_frame.paragraphs:
                        for run in paragraph.runs:
                            if find_text in run.text:
                                run.text = run.text.replace(find_text, replace_text)
                                count += 1

        handle.dirty = True
        return ToolResult.ok(
            f"Replaced {count} occurrence(s) of \"{find_text}\" with \"{replace_text}\"",
            summary=f"Replaced {count} occurrence(s)",
        )
