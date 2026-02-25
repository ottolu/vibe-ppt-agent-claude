"""Export tools: PDF export via LibreOffice headless."""

from __future__ import annotations

import subprocess
import tempfile
from pathlib import Path

from ppt_agent.tools.base import Tool, ToolResult


class ExportPDFTool(Tool):
    name = "export_pdf"
    description = "Export the current presentation to PDF. Requires LibreOffice to be installed."
    input_schema = {
        "type": "object",
        "properties": {
            "output_path": {
                "type": "string",
                "description": "Output PDF file path. If omitted, uses the presentation name with .pdf extension.",
            },
        },
        "required": [],
    }

    async def execute(self, input_data, session) -> ToolResult:
        if not session.has_active_ppt():
            return ToolResult.error("No presentation is currently open")

        handle = session.get_active_ppt()

        # Save to a temp file first
        with tempfile.NamedTemporaryFile(suffix=".pptx", delete=False) as tmp:
            handle.prs.save(tmp.name)
            tmp_pptx = Path(tmp.name)

        # Determine output path
        output_path = input_data.get("output_path")
        if output_path:
            pdf_path = Path(output_path)
        elif handle.save_path:
            pdf_path = handle.save_path.with_suffix(".pdf")
        elif handle.source_path:
            pdf_path = handle.source_path.with_suffix(".pdf")
        else:
            pdf_path = Path("presentation.pdf")

        # Find LibreOffice
        lo_path = _find_libreoffice()
        if lo_path is None:
            # Fallback: just save the pptx and inform user
            tmp_pptx.unlink(missing_ok=True)
            return ToolResult.error(
                "LibreOffice not found. Install it for PDF export.\n"
                "macOS: brew install --cask libreoffice\n"
                "Linux: sudo apt install libreoffice"
            )

        # Convert using LibreOffice headless
        with tempfile.TemporaryDirectory() as outdir:
            cmd = [
                lo_path,
                "--headless",
                "--convert-to", "pdf",
                "--outdir", outdir,
                str(tmp_pptx),
            ]
            try:
                result = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
            except subprocess.TimeoutExpired:
                tmp_pptx.unlink(missing_ok=True)
                return ToolResult.error("LibreOffice conversion timed out")

            if result.returncode != 0:
                tmp_pptx.unlink(missing_ok=True)
                return ToolResult.error(f"LibreOffice conversion failed: {result.stderr}")

            # Find the generated PDF
            generated = list(Path(outdir).glob("*.pdf"))
            if not generated:
                tmp_pptx.unlink(missing_ok=True)
                return ToolResult.error("PDF conversion produced no output")

            # Move to target location
            import shutil
            shutil.move(str(generated[0]), str(pdf_path))

        tmp_pptx.unlink(missing_ok=True)
        return ToolResult.ok(
            f"Exported PDF to {pdf_path}",
            summary=f"Exported PDF to {pdf_path}",
        )


def _find_libreoffice() -> str | None:
    """Find LibreOffice executable on the system."""
    import shutil

    # Common names/paths
    candidates = [
        "libreoffice",
        "soffice",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/usr/bin/libreoffice",
        "/usr/local/bin/libreoffice",
    ]
    for candidate in candidates:
        if shutil.which(candidate):
            return candidate
        if Path(candidate).is_file():
            return candidate
    return None
