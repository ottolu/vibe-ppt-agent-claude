"""Preview tools: render slides and get visual feedback."""

from __future__ import annotations

import base64
import tempfile
from pathlib import Path

from ppt_agent.tools.base import Tool, ToolResult


class PreviewSlideTool(Tool):
    name = "preview_slide"
    description = "Render a slide to PNG and return it as an image for visual inspection. Also runs rule-based validation. Use this after making changes to verify the visual result."
    input_schema = {
        "type": "object",
        "properties": {
            "slide_number": {
                "type": "integer",
                "description": "1-based slide number to preview",
            },
            "dpi": {
                "type": "integer",
                "description": "Resolution in DPI (default 150)",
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
        dpi = input_data.get("dpi", 150)

        if slide_idx < 0 or slide_idx >= handle.slide_count:
            return ToolResult.error(
                f"Invalid slide number {slide_num}. Presentation has {handle.slide_count} slides."
            )

        # Run rule-based validation first
        from ppt_agent.preview.validator import validate_presentation, format_issues
        all_issues = validate_presentation(handle.prs)
        slide_issues = [i for i in all_issues if i.slide_number == slide_num]
        validation_text = format_issues(slide_issues) if slide_issues else "No validation issues."

        # Try to render via LibreOffice
        from ppt_agent.preview.renderer import render_slide_to_png
        png_path = render_slide_to_png(handle.prs, slide_idx, dpi=dpi)

        if png_path and png_path.exists():
            # Return as image content block for Vision
            image_data = png_path.read_bytes()
            b64_image = base64.b64encode(image_data).decode("ascii")

            # Build multipart content: image + validation text
            content = [
                {
                    "type": "image",
                    "source": {
                        "type": "base64",
                        "media_type": "image/png",
                        "data": b64_image,
                    },
                },
                {
                    "type": "text",
                    "text": f"Preview of slide {slide_num}.\n\nValidation:\n{validation_text}",
                },
            ]

            # Clean up temp file
            png_path.unlink(missing_ok=True)

            return ToolResult(
                success=True,
                content=str(content),  # Will be parsed by agent
                summary=f"Rendered slide {slide_num} preview",
                is_error=False,
            )
        else:
            # Fallback: return just validation without image
            from ppt_agent.core.ppt_repr import generate_slide_detail
            slide = handle.get_slide(slide_idx)
            detail = generate_slide_detail(slide, slide_idx)

            return ToolResult.ok(
                f"[LibreOffice not available — text-only preview]\n\n{detail}\n\nValidation:\n{validation_text}",
                summary=f"Text preview of slide {slide_num} (no renderer)",
            )


class PreviewAllTool(Tool):
    name = "preview_all"
    description = "Render all slides to PNG and run validation on the entire presentation. Returns a summary with issue counts per slide."
    input_schema = {
        "type": "object",
        "properties": {},
        "required": [],
    }

    async def execute(self, input_data, session) -> ToolResult:
        if not session.has_active_ppt():
            return ToolResult.error("No presentation is currently open")

        handle = session.get_active_ppt()

        # Run full validation
        from ppt_agent.preview.validator import validate_presentation, format_issues
        issues = validate_presentation(handle.prs)

        # Group by slide
        slide_issues: dict[int, list] = {}
        for issue in issues:
            slide_issues.setdefault(issue.slide_number, []).append(issue)

        lines = [f"Presentation: {handle.slide_count} slides", ""]

        for idx in range(handle.slide_count):
            slide_num = idx + 1
            si = slide_issues.get(slide_num, [])
            errors = sum(1 for i in si if i.severity == "error")
            warnings = sum(1 for i in si if i.severity == "warning")
            infos = sum(1 for i in si if i.severity == "info")

            status = "OK" if not si else f"{errors}E {warnings}W {infos}I"
            lines.append(f"  Slide {slide_num}: {status}")

        lines.append("")
        lines.append(format_issues(issues))

        # Try to render all slides
        from ppt_agent.preview.renderer import render_all_slides
        with tempfile.TemporaryDirectory() as tmpdir:
            paths = render_all_slides(handle.prs, Path(tmpdir))
            if paths:
                lines.insert(1, f"Rendered {len(paths)} slide images.")
            else:
                lines.insert(1, "(LibreOffice not available — validation only)")

        return ToolResult.ok(
            "\n".join(lines),
            summary=f"Validated {handle.slide_count} slides, {len(issues)} issues",
        )
