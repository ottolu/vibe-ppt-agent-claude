"""Template tools: analyze and apply templates."""

from __future__ import annotations

from pathlib import Path

from ppt_agent.tools.base import Tool, ToolResult


class AnalyzeTemplateTool(Tool):
    name = "analyze_template"
    description = "Analyze a .pptx template file to extract available layouts, color scheme, and font information."
    input_schema = {
        "type": "object",
        "properties": {
            "path": {
                "type": "string",
                "description": "Path to the .pptx template file",
            },
        },
        "required": ["path"],
    }

    async def execute(self, input_data, session) -> ToolResult:
        from pptx import Presentation
        from pptx.oxml.ns import qn

        path = Path(input_data["path"])
        if not path.exists():
            return ToolResult.error(f"File not found: {path}")

        prs = Presentation(str(path))
        lines = [f"## Template Analysis: {path.name}", ""]

        # Slide layouts
        lines.append("### Available Layouts:")
        for i, layout in enumerate(prs.slide_layouts):
            ph_count = len(layout.placeholders)
            lines.append(f"  [{i}] {layout.name} ({ph_count} placeholders)")

        # Color scheme from theme
        lines.append("")
        lines.append("### Color Scheme:")
        try:
            theme = prs.slide_masters[0].element.find(
                qn("p:cSld") + "/.." + "/" + qn("p:txStyles"),
            )
            # Extract theme colors from the slide master XML
            master_el = prs.slide_masters[0].element
            theme_el = master_el.find(".//" + qn("a:theme"))
            if theme_el is not None:
                clrScheme = theme_el.find(".//" + qn("a:clrScheme"))
                if clrScheme is not None:
                    for child in clrScheme:
                        tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
                        srgb = child.find(qn("a:srgbClr"))
                        sys_clr = child.find(qn("a:sysClr"))
                        if srgb is not None:
                            lines.append(f"  {tag}: #{srgb.get('val')}")
                        elif sys_clr is not None:
                            lines.append(f"  {tag}: system({sys_clr.get('val')})")
        except Exception:
            lines.append("  (Could not extract color scheme)")

        # Font info
        lines.append("")
        lines.append("### Fonts:")
        fonts_found = set()
        for slide_layout in prs.slide_layouts:
            for shape in slide_layout.placeholders:
                if shape.has_text_frame:
                    for para in shape.text_frame.paragraphs:
                        for run in para.runs:
                            if run.font.name:
                                fonts_found.add(run.font.name)
        if fonts_found:
            for f in sorted(fonts_found):
                lines.append(f"  - {f}")
        else:
            lines.append("  (No explicit fonts found in placeholders)")

        # Slide dimensions
        lines.append("")
        w = prs.slide_width / 914400
        h = prs.slide_height / 914400
        lines.append(f"### Dimensions: {w:.2f}\" × {h:.2f}\"")

        result = "\n".join(lines)
        return ToolResult.ok(result, summary=f"Analyzed template: {path.name}")


class ApplyTemplateTool(Tool):
    name = "apply_template"
    description = "Apply a .pptx template's theme (colors, fonts, slide masters) to the current presentation. Existing slide content is preserved but restyled."
    input_schema = {
        "type": "object",
        "properties": {
            "template_path": {
                "type": "string",
                "description": "Path to the .pptx template file",
            },
        },
        "required": ["template_path"],
    }
    mutates_ppt = True

    async def execute(self, input_data, session) -> ToolResult:
        if not session.has_active_ppt():
            return ToolResult.error("No presentation is currently open")

        from pptx import Presentation
        from pptx.oxml.ns import qn
        from copy import deepcopy

        template_path = Path(input_data["template_path"])
        if not template_path.exists():
            return ToolResult.error(f"Template not found: {template_path}")

        handle = session.get_active_ppt()
        prs = handle.prs
        tmpl = Presentation(str(template_path))

        try:
            # Copy theme from template's first slide master
            tmpl_master = tmpl.slide_masters[0]
            curr_master = prs.slide_masters[0]

            # Replace theme element
            tmpl_theme = tmpl_master.element.find('.//' + qn('a:theme'))
            curr_theme = curr_master.element.find('.//' + qn('a:theme'))

            if tmpl_theme is not None and curr_theme is not None:
                parent = curr_theme.getparent()
                idx = list(parent).index(curr_theme)
                parent.remove(curr_theme)
                parent.insert(idx, deepcopy(tmpl_theme))

            # Copy slide dimensions
            prs.slide_width = tmpl.slide_width
            prs.slide_height = tmpl.slide_height

            # Extract info for summary
            lines = ["Applied template successfully:"]
            lines.append(f"  Dimensions: {tmpl.slide_width / 914400:.2f}\" x {tmpl.slide_height / 914400:.2f}\"")
            lines.append(f"  Layouts available: {len(tmpl.slide_layouts)}")

            # Try to extract color scheme info
            new_theme = curr_master.element.find('.//' + qn('a:theme'))
            if new_theme is not None:
                clrScheme = new_theme.find('.//' + qn('a:clrScheme'))
                if clrScheme is not None:
                    scheme_name = clrScheme.get('name', 'Unknown')
                    lines.append(f"  Color scheme: {scheme_name}")

            handle.dirty = True
            result_text = "\n".join(lines)
            return ToolResult.ok(result_text, summary="Applied template theme")

        except Exception as e:
            return ToolResult.error(f"Failed to apply template: {e}")
