"""Layout helper tools: background, lines, notes, and alignment."""

from __future__ import annotations

from ppt_agent.tools.base import Tool, ToolResult


class SetSlideBackgroundTool(Tool):
    name = "set_slide_background"
    description = "Set the background of a slide to a solid color or gradient."
    input_schema = {
        "type": "object",
        "properties": {
            "slide_number": {"type": "integer", "description": "1-based slide number"},
            "color": {"type": "string", "description": "Solid background color as hex e.g. '#1B2A4A'"},
            "gradient_from": {"type": "string", "description": "Gradient start color (top/left)"},
            "gradient_to": {"type": "string", "description": "Gradient end color (bottom/right)"},
            "gradient_angle": {"type": "number", "description": "Gradient angle in degrees (0=left-to-right, 90=top-to-bottom, default 90)"},
        },
        "required": ["slide_number"],
    }
    mutates_ppt = True

    async def execute(self, input_data, session) -> ToolResult:
        if not session.has_active_ppt():
            return ToolResult.error("No presentation is currently open")

        handle = session.get_active_ppt()
        slide = handle.get_slide(input_data["slide_number"] - 1)
        if slide is None:
            return ToolResult.error(f"Invalid slide number {input_data['slide_number']}")

        bg = slide.background
        fill = bg.fill

        if "gradient_from" in input_data and "gradient_to" in input_data:
            from ppt_agent.utils.color_utils import parse_color
            from pptx.oxml.ns import qn
            from lxml import etree

            fill.gradient()
            # Access the XML directly for gradient control
            bgPr = slide.background._element
            # Clear existing fill
            for child in list(bgPr):
                if child.tag.endswith('}bgPr'):
                    bgPr_el = child
                    break
            else:
                bgPr_el = bgPr

            # Build gradient fill XML — use underlying XML element
            fill_xml = fill._fill._element if hasattr(fill._fill, '_element') else fill._fill
            gsLst = fill_xml.find(qn('a:gsLst'))
            if gsLst is not None:
                # Clear existing stops
                for gs in list(gsLst):
                    gsLst.remove(gs)

                # Add start color
                gs1 = etree.SubElement(gsLst, qn('a:gs'))
                gs1.set('pos', '0')
                srgb1 = etree.SubElement(gs1, qn('a:srgbClr'))
                c1 = parse_color(input_data["gradient_from"])
                srgb1.set('val', f'{c1[0]:02X}{c1[1]:02X}{c1[2]:02X}')

                # Add end color
                gs2 = etree.SubElement(gsLst, qn('a:gs'))
                gs2.set('pos', '100000')
                srgb2 = etree.SubElement(gs2, qn('a:srgbClr'))
                c2 = parse_color(input_data["gradient_to"])
                srgb2.set('val', f'{c2[0]:02X}{c2[1]:02X}{c2[2]:02X}')

            # Set angle
            angle = input_data.get("gradient_angle", 90)
            lin = fill_xml.find(qn('a:lin'))
            if lin is None:
                lin = etree.SubElement(fill_xml, qn('a:lin'))
            lin.set('ang', str(int(angle * 60000)))
            lin.set('scaled', '1')

            handle.dirty = True
            return ToolResult.ok(
                f"Set gradient background on slide {input_data['slide_number']}",
                summary=f"Set gradient background on slide {input_data['slide_number']}",
            )

        elif "color" in input_data:
            from ppt_agent.utils.color_utils import parse_color
            fill.solid()
            fill.fore_color.rgb = parse_color(input_data["color"])
            handle.dirty = True
            return ToolResult.ok(
                f"Set background color {input_data['color']} on slide {input_data['slide_number']}",
                summary=f"Set background on slide {input_data['slide_number']}",
            )

        return ToolResult.error("Specify either 'color' or 'gradient_from'+'gradient_to'")


class AddLineTool(Tool):
    name = "add_line"
    description = "Add a line (connector/divider) to a slide. Useful for visual separators."
    input_schema = {
        "type": "object",
        "properties": {
            "slide_number": {"type": "integer", "description": "1-based slide number"},
            "start_x": {"type": "number", "description": "Start X position in inches"},
            "start_y": {"type": "number", "description": "Start Y position in inches"},
            "end_x": {"type": "number", "description": "End X position in inches"},
            "end_y": {"type": "number", "description": "End Y position in inches"},
            "color": {"type": "string", "description": "Line color as hex (default '#CCCCCC')"},
            "width": {"type": "number", "description": "Line width in points (default 1.0)"},
        },
        "required": ["slide_number", "start_x", "start_y", "end_x", "end_y"],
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

        connector = slide.shapes.add_connector(
            1,  # MSO_CONNECTOR.STRAIGHT
            Inches(input_data["start_x"]),
            Inches(input_data["start_y"]),
            Inches(input_data["end_x"]),
            Inches(input_data["end_y"]),
        )

        line_width = input_data.get("width", 1.0)
        connector.line.width = Pt(line_width)

        if "color" in input_data:
            from ppt_agent.utils.color_utils import parse_color
            connector.line.color.rgb = parse_color(input_data["color"])
        else:
            from pptx.dml.color import RGBColor
            connector.line.color.rgb = RGBColor(0xCC, 0xCC, 0xCC)

        handle.dirty = True
        handle.rebuild_index()
        return ToolResult.ok(
            f"Added line on slide {input_data['slide_number']}",
            summary=f"Added line on slide {input_data['slide_number']}",
        )


class SetSpeakerNotesTool(Tool):
    name = "set_speaker_notes"
    description = "Set speaker notes for a slide."
    input_schema = {
        "type": "object",
        "properties": {
            "slide_number": {"type": "integer", "description": "1-based slide number"},
            "notes": {"type": "string", "description": "Speaker notes text"},
        },
        "required": ["slide_number", "notes"],
    }
    mutates_ppt = True

    async def execute(self, input_data, session) -> ToolResult:
        if not session.has_active_ppt():
            return ToolResult.error("No presentation is currently open")

        handle = session.get_active_ppt()
        slide = handle.get_slide(input_data["slide_number"] - 1)
        if slide is None:
            return ToolResult.error(f"Invalid slide number {input_data['slide_number']}")

        notes_slide = slide.notes_slide
        notes_slide.notes_text_frame.text = input_data["notes"]

        handle.dirty = True
        return ToolResult.ok(
            f"Set speaker notes on slide {input_data['slide_number']}",
            summary=f"Set notes on slide {input_data['slide_number']}",
        )


class DuplicateSlideTool(Tool):
    name = "duplicate_slide"
    description = "Duplicate an existing slide."
    input_schema = {
        "type": "object",
        "properties": {
            "slide_number": {"type": "integer", "description": "1-based slide number to duplicate"},
        },
        "required": ["slide_number"],
    }
    mutates_ppt = True

    async def execute(self, input_data, session) -> ToolResult:
        if not session.has_active_ppt():
            return ToolResult.error("No presentation is currently open")

        handle = session.get_active_ppt()
        slide_idx = input_data["slide_number"] - 1

        if slide_idx < 0 or slide_idx >= handle.slide_count:
            return ToolResult.error(f"Invalid slide number {input_data['slide_number']}")

        from ppt_agent.utils.lxml_helpers import duplicate_slide
        duplicate_slide(handle.prs, slide_idx)

        handle.dirty = True
        handle.rebuild_index()
        new_count = handle.slide_count
        return ToolResult.ok(
            f"Duplicated slide {input_data['slide_number']}. Now {new_count} slides.",
            summary=f"Duplicated slide {input_data['slide_number']}",
        )
