"""Shape manipulation tools: add, move/resize, delete, style."""

from __future__ import annotations

from ppt_agent.tools.base import Tool, ToolResult


class AddShapeTool(Tool):
    name = "add_shape"
    description = "Add an auto shape (rectangle, oval, arrow, etc.) to a slide."
    input_schema = {
        "type": "object",
        "properties": {
            "slide_number": {
                "type": "integer",
                "description": "1-based slide number",
            },
            "shape_type": {
                "type": "string",
                "enum": [
                    "rectangle", "rounded_rectangle", "oval", "triangle",
                    "right_arrow", "left_arrow", "up_arrow", "down_arrow",
                    "star_5_point", "heart", "lightning_bolt", "chevron",
                    "pentagon", "hexagon", "cloud", "line",
                ],
                "description": "Type of shape to add",
            },
            "left": {"type": "number", "description": "Left position in inches"},
            "top": {"type": "number", "description": "Top position in inches"},
            "width": {"type": "number", "description": "Width in inches"},
            "height": {"type": "number", "description": "Height in inches"},
            "fill_color": {
                "type": "string",
                "description": "Fill color as hex e.g. '#4472C4' (optional)",
            },
            "text": {
                "type": "string",
                "description": "Text to place inside the shape (optional)",
            },
            "no_line": {
                "type": "boolean",
                "description": "Remove shape outline/border (optional, default false)",
            },
            "text_color": {
                "type": "string",
                "description": "Text color as hex e.g. '#FFFFFF' (optional)",
            },
            "font_size": {
                "type": "number",
                "description": "Font size in points for shape text (optional)",
            },
            "text_alignment": {
                "type": "string",
                "enum": ["left", "center", "right"],
                "description": "Text horizontal alignment (optional)",
            },
        },
        "required": ["slide_number", "shape_type", "left", "top", "width", "height"],
    }
    mutates_ppt = True

    async def execute(self, input_data, session) -> ToolResult:
        if not session.has_active_ppt():
            return ToolResult.error("No presentation is currently open")

        from pptx.util import Inches
        from pptx.enum.shapes import MSO_SHAPE

        handle = session.get_active_ppt()
        slide = handle.get_slide(input_data["slide_number"] - 1)
        if slide is None:
            return ToolResult.error(f"Invalid slide number {input_data['slide_number']}")

        shape_map = {
            "rectangle": MSO_SHAPE.RECTANGLE,
            "rounded_rectangle": MSO_SHAPE.ROUNDED_RECTANGLE,
            "oval": MSO_SHAPE.OVAL,
            "triangle": MSO_SHAPE.ISOSCELES_TRIANGLE,
            "right_arrow": MSO_SHAPE.RIGHT_ARROW,
            "left_arrow": MSO_SHAPE.LEFT_ARROW,
            "up_arrow": MSO_SHAPE.UP_ARROW,
            "down_arrow": MSO_SHAPE.DOWN_ARROW,
            "star_5_point": MSO_SHAPE.STAR_5_POINT,
            "heart": MSO_SHAPE.HEART,
            "lightning_bolt": MSO_SHAPE.LIGHTNING_BOLT,
            "chevron": MSO_SHAPE.CHEVRON,
            "pentagon": MSO_SHAPE.PENTAGON,
            "hexagon": MSO_SHAPE.HEXAGON,
            "cloud": MSO_SHAPE.CLOUD,
            "line": MSO_SHAPE.RECTANGLE,  # fallback, lines handled differently
        }

        mso_type = shape_map.get(input_data["shape_type"], MSO_SHAPE.RECTANGLE)

        shape = slide.shapes.add_shape(
            mso_type,
            Inches(input_data["left"]),
            Inches(input_data["top"]),
            Inches(input_data["width"]),
            Inches(input_data["height"]),
        )

        if "fill_color" in input_data:
            from ppt_agent.utils.color_utils import parse_color
            shape.fill.solid()
            shape.fill.fore_color.rgb = parse_color(input_data["fill_color"])

        if input_data.get("no_line"):
            shape.line.fill.background()

        if "text" in input_data:
            from pptx.util import Pt
            from pptx.enum.text import PP_ALIGN
            tf = shape.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            run = p.add_run()
            run.text = input_data["text"]
            if "text_color" in input_data:
                from ppt_agent.utils.color_utils import parse_color as pc
                run.font.color.rgb = pc(input_data["text_color"])
            if "font_size" in input_data:
                run.font.size = Pt(input_data["font_size"])
            alignment = input_data.get("text_alignment")
            if alignment:
                align_map = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
                p.alignment = align_map.get(alignment, PP_ALIGN.CENTER)

        handle.dirty = True
        handle.rebuild_index()
        return ToolResult.ok(
            f"Added {input_data['shape_type']} [{shape.shape_id}] on slide {input_data['slide_number']}",
            summary=f"Added {input_data['shape_type']} [{shape.shape_id}]",
        )


class MoveResizeShapeTool(Tool):
    name = "move_resize_shape"
    description = "Move and/or resize a shape by its shape_id. Specify any combination of left, top, width, height."
    input_schema = {
        "type": "object",
        "properties": {
            "shape_id": {"type": "integer", "description": "Shape ID"},
            "left": {"type": "number", "description": "New left position in inches (optional)"},
            "top": {"type": "number", "description": "New top position in inches (optional)"},
            "width": {"type": "number", "description": "New width in inches (optional)"},
            "height": {"type": "number", "description": "New height in inches (optional)"},
        },
        "required": ["shape_id"],
    }
    mutates_ppt = True

    async def execute(self, input_data, session) -> ToolResult:
        if not session.has_active_ppt():
            return ToolResult.error("No presentation is currently open")

        from pptx.util import Inches

        handle = session.get_active_ppt()
        result = handle.get_shape(input_data["shape_id"])
        if result is None:
            return ToolResult.error(f"Shape {input_data['shape_id']} not found")

        slide_idx, shape = result
        changes = []
        if "left" in input_data:
            shape.left = Inches(input_data["left"])
            changes.append(f"left={input_data['left']}\"")
        if "top" in input_data:
            shape.top = Inches(input_data["top"])
            changes.append(f"top={input_data['top']}\"")
        if "width" in input_data:
            shape.width = Inches(input_data["width"])
            changes.append(f"width={input_data['width']}\"")
        if "height" in input_data:
            shape.height = Inches(input_data["height"])
            changes.append(f"height={input_data['height']}\"")

        if not changes:
            return ToolResult.error("No position/size changes specified")

        handle.dirty = True
        desc = ", ".join(changes)
        return ToolResult.ok(
            f"Updated shape [{input_data['shape_id']}]: {desc}",
            summary=f"Moved/resized shape [{input_data['shape_id']}]",
        )


class DeleteShapeTool(Tool):
    name = "delete_shape"
    description = "Delete a shape from a slide by its shape_id."
    input_schema = {
        "type": "object",
        "properties": {
            "shape_id": {"type": "integer", "description": "Shape ID to delete"},
        },
        "required": ["shape_id"],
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
        sp = shape._element
        sp.getparent().remove(sp)

        handle.dirty = True
        handle.rebuild_index()
        return ToolResult.ok(
            f"Deleted shape [{input_data['shape_id']}] from slide {slide_idx + 1}",
            summary=f"Deleted shape [{input_data['shape_id']}]",
        )


class SetShapeStyleTool(Tool):
    name = "set_shape_style"
    description = "Set visual style properties of a shape: fill, line, rotation, opacity, shadow, gradient fill, z-order, and line dash style."
    input_schema = {
        "type": "object",
        "properties": {
            "shape_id": {"type": "integer", "description": "Shape ID"},
            "fill_color": {"type": "string", "description": "Fill color as hex e.g. '#4472C4'"},
            "no_fill": {"type": "boolean", "description": "Remove fill (transparent)"},
            "line_color": {"type": "string", "description": "Line/border color as hex"},
            "line_width": {"type": "number", "description": "Line width in points"},
            "no_line": {"type": "boolean", "description": "Remove line/border"},
            "rotation": {"type": "number", "description": "Rotation angle in degrees (0-360)"},
            "opacity": {"type": "number", "description": "Shape opacity 0-100 (100=fully opaque, 0=fully transparent)"},
            "shadow": {
                "type": "object",
                "description": "Drop shadow effect",
                "properties": {
                    "type": {"type": "string", "enum": ["outer", "inner"], "description": "Shadow type (default outer)"},
                    "color": {"type": "string", "description": "Shadow color as hex (default '#000000')"},
                    "blur": {"type": "number", "description": "Blur radius in points (default 4)"},
                    "offset_x": {"type": "number", "description": "Horizontal offset in points (default 3)"},
                    "offset_y": {"type": "number", "description": "Vertical offset in points (default 3)"},
                    "opacity": {"type": "number", "description": "Shadow opacity 0-100 (default 50)"},
                },
            },
            "gradient_fill": {
                "type": "object",
                "description": "Gradient fill (overrides fill_color)",
                "properties": {
                    "color_from": {"type": "string", "description": "Start color as hex"},
                    "color_to": {"type": "string", "description": "End color as hex"},
                    "angle": {"type": "number", "description": "Gradient angle in degrees (default 90, top-to-bottom)"},
                },
                "required": ["color_from", "color_to"],
            },
            "z_order": {
                "type": "string",
                "enum": ["bring_to_front", "send_to_back", "bring_forward", "send_backward"],
                "description": "Change shape stacking order",
            },
            "line_dash_style": {
                "type": "string",
                "enum": ["solid", "dash", "dot", "dash_dot", "long_dash"],
                "description": "Line/border dash style",
            },
        },
        "required": ["shape_id"],
    }
    mutates_ppt = True

    async def execute(self, input_data, session) -> ToolResult:
        if not session.has_active_ppt():
            return ToolResult.error("No presentation is currently open")

        from pptx.util import Pt, Emu

        handle = session.get_active_ppt()
        result = handle.get_shape(input_data["shape_id"])
        if result is None:
            return ToolResult.error(f"Shape {input_data['shape_id']} not found")

        slide_idx, shape = result
        changes = []

        # Fill
        if input_data.get("no_fill"):
            shape.fill.background()
            changes.append("no fill")
        elif "gradient_fill" in input_data:
            gf = input_data["gradient_fill"]
            self._apply_gradient_fill(shape, gf["color_from"], gf["color_to"], gf.get("angle", 90))
            changes.append(f"gradient {gf['color_from']}→{gf['color_to']}")
        elif "fill_color" in input_data:
            from ppt_agent.utils.color_utils import parse_color
            shape.fill.solid()
            shape.fill.fore_color.rgb = parse_color(input_data["fill_color"])
            changes.append(f"fill={input_data['fill_color']}")

        # Line
        if input_data.get("no_line"):
            shape.line.fill.background()
            changes.append("no line")
        else:
            if "line_color" in input_data:
                from ppt_agent.utils.color_utils import parse_color
                shape.line.color.rgb = parse_color(input_data["line_color"])
                changes.append(f"line_color={input_data['line_color']}")
            if "line_width" in input_data:
                shape.line.width = Pt(input_data["line_width"])
                changes.append(f"line_width={input_data['line_width']}pt")
            if "line_dash_style" in input_data:
                from pptx.enum.dml import MSO_LINE_DASH_STYLE
                dash_map = {
                    "solid": MSO_LINE_DASH_STYLE.SOLID,
                    "dash": MSO_LINE_DASH_STYLE.DASH,
                    "dot": MSO_LINE_DASH_STYLE.ROUND_DOT,
                    "dash_dot": MSO_LINE_DASH_STYLE.DASH_DOT,
                    "long_dash": MSO_LINE_DASH_STYLE.LONG_DASH,
                }
                shape.line.dash_style = dash_map.get(input_data["line_dash_style"], MSO_LINE_DASH_STYLE.SOLID)
                changes.append(f"dash={input_data['line_dash_style']}")

        # Rotation
        if "rotation" in input_data:
            shape.rotation = input_data["rotation"]
            changes.append(f"rotation={input_data['rotation']}°")

        # Opacity
        if "opacity" in input_data:
            self._apply_opacity(shape, input_data["opacity"])
            changes.append(f"opacity={input_data['opacity']}%")

        # Shadow
        if "shadow" in input_data:
            self._apply_shadow(shape, input_data["shadow"])
            changes.append("shadow")

        # Z-order
        if "z_order" in input_data:
            self._apply_z_order(shape, input_data["z_order"])
            changes.append(f"z={input_data['z_order']}")

        if not changes:
            return ToolResult.error("No style changes specified")

        handle.dirty = True
        desc = ", ".join(changes)
        return ToolResult.ok(
            f"Styled shape [{input_data['shape_id']}]: {desc}",
            summary=f"Styled shape [{input_data['shape_id']}]",
        )

    @staticmethod
    def _apply_gradient_fill(shape, color_from: str, color_to: str, angle: float):
        from lxml import etree
        from pptx.oxml.ns import qn
        from ppt_agent.utils.color_utils import parse_color

        shape.fill.gradient()
        # Access the underlying XML element (not the python-pptx wrapper)
        fill_xml = shape.fill._fill._element if hasattr(shape.fill._fill, '_element') else shape.fill._fill
        gsLst = fill_xml.find(qn("a:gsLst"))
        if gsLst is not None:
            for gs in list(gsLst):
                gsLst.remove(gs)

            gs1 = etree.SubElement(gsLst, qn("a:gs"))
            gs1.set("pos", "0")
            srgb1 = etree.SubElement(gs1, qn("a:srgbClr"))
            c1 = parse_color(color_from)
            srgb1.set("val", f"{c1[0]:02X}{c1[1]:02X}{c1[2]:02X}")

            gs2 = etree.SubElement(gsLst, qn("a:gs"))
            gs2.set("pos", "100000")
            srgb2 = etree.SubElement(gs2, qn("a:srgbClr"))
            c2 = parse_color(color_to)
            srgb2.set("val", f"{c2[0]:02X}{c2[1]:02X}{c2[2]:02X}")

        lin = fill_xml.find(qn("a:lin"))
        if lin is None:
            lin = etree.SubElement(fill_xml, qn("a:lin"))
        lin.set("ang", str(int(angle * 60000)))
        lin.set("scaled", "1")

    @staticmethod
    def _apply_opacity(shape, opacity: float):
        from lxml import etree
        from pptx.oxml.ns import qn

        # Opacity is set via a:alpha on the fill's srgbClr element
        sp = shape._element
        spPr = sp.find(qn("p:spPr"))
        if spPr is None:
            spPr = sp.find(qn("a:spPr"))
        if spPr is None:
            return
        # Find the solidFill or gradFill
        for fill_tag in ("a:solidFill", "a:gradFill"):
            fill_el = spPr.find(qn(fill_tag))
            if fill_el is not None:
                # Find color element and add alpha
                for clr_tag in ("a:srgbClr", "a:schemeClr"):
                    for clr in fill_el.iter(qn(clr_tag)):
                        # Remove existing alpha
                        for old_alpha in clr.findall(qn("a:alpha")):
                            clr.remove(old_alpha)
                        alpha = etree.SubElement(clr, qn("a:alpha"))
                        alpha.set("val", str(int(opacity * 1000)))
                break

    @staticmethod
    def _apply_shadow(shape, shadow_cfg: dict):
        from lxml import etree
        from pptx.oxml.ns import qn
        from ppt_agent.utils.color_utils import parse_color

        sp = shape._element
        spPr = sp.find(qn("p:spPr"))
        if spPr is None:
            spPr = sp.find(qn("a:spPr"))
        if spPr is None:
            return

        # Remove existing effectLst
        for old in spPr.findall(qn("a:effectLst")):
            spPr.remove(old)

        effectLst = etree.SubElement(spPr, qn("a:effectLst"))

        shadow_type = shadow_cfg.get("type", "outer")
        tag = "a:outerShdw" if shadow_type == "outer" else "a:innerShdw"
        shdw = etree.SubElement(effectLst, qn(tag))

        blur_pt = shadow_cfg.get("blur", 4)
        shdw.set("blurRad", str(int(blur_pt * 12700)))  # pt to EMU

        offset_x_pt = shadow_cfg.get("offset_x", 3)
        offset_y_pt = shadow_cfg.get("offset_y", 3)
        shdw.set("dist", str(int(((offset_x_pt**2 + offset_y_pt**2) ** 0.5) * 12700)))

        import math
        if offset_x_pt != 0 or offset_y_pt != 0:
            angle_rad = math.atan2(offset_y_pt, offset_x_pt)
            angle_60k = int(math.degrees(angle_rad) * 60000)
            shdw.set("dir", str(angle_60k))

        shadow_opacity = shadow_cfg.get("opacity", 50)
        color_hex = shadow_cfg.get("color", "#000000")
        c = parse_color(color_hex)
        srgb = etree.SubElement(shdw, qn("a:srgbClr"))
        srgb.set("val", f"{c[0]:02X}{c[1]:02X}{c[2]:02X}")
        alpha = etree.SubElement(srgb, qn("a:alpha"))
        alpha.set("val", str(int(shadow_opacity * 1000)))

    @staticmethod
    def _apply_z_order(shape, z_order: str):
        sp = shape._element
        parent = sp.getparent()
        if parent is None:
            return

        siblings = list(parent)
        if z_order == "bring_to_front":
            parent.remove(sp)
            parent.append(sp)
        elif z_order == "send_to_back":
            parent.remove(sp)
            parent.insert(0, sp)
        elif z_order == "bring_forward":
            idx = siblings.index(sp)
            if idx < len(siblings) - 1:
                parent.remove(sp)
                parent.insert(idx + 1, sp)
        elif z_order == "send_backward":
            idx = siblings.index(sp)
            if idx > 0:
                parent.remove(sp)
                parent.insert(idx - 1, sp)
