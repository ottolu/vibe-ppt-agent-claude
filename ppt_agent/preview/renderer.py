"""LibreOffice headless renderer: PPTX -> PNG/PDF."""

from __future__ import annotations

import subprocess
import tempfile
from pathlib import Path
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from pptx.presentation import Presentation


def render_slide_to_png(
    prs: Presentation,
    slide_idx: int,
    output_path: Path | None = None,
    dpi: int = 150,
) -> Path | None:
    """Render a single slide to PNG via LibreOffice.

    Exports the full presentation to PDF, then extracts the target page as PNG.
    Returns the path to the PNG file, or None if rendering failed.
    """
    from ppt_agent.tools.export_tools import _find_libreoffice

    lo_path = _find_libreoffice()
    if lo_path is None:
        return None

    with tempfile.TemporaryDirectory() as tmpdir:
        tmpdir = Path(tmpdir)

        # Save pptx
        pptx_path = tmpdir / "temp.pptx"
        prs.save(str(pptx_path))

        # Convert to PDF
        cmd = [lo_path, "--headless", "--convert-to", "pdf", "--outdir", str(tmpdir), str(pptx_path)]
        try:
            subprocess.run(cmd, capture_output=True, timeout=60, check=True)
        except (subprocess.TimeoutExpired, subprocess.CalledProcessError):
            return None

        pdf_path = tmpdir / "temp.pdf"
        if not pdf_path.exists():
            return None

        # Convert PDF page to PNG using pdf2image
        try:
            from pdf2image import convert_from_path
            images = convert_from_path(
                str(pdf_path),
                first_page=slide_idx + 1,
                last_page=slide_idx + 1,
                dpi=dpi,
            )
        except Exception:
            return None

        if not images:
            return None

        if output_path is None:
            output_path = Path(tempfile.mktemp(suffix=".png"))

        images[0].save(str(output_path), "PNG")
        return output_path


def render_all_slides(
    prs: Presentation,
    output_dir: Path,
    dpi: int = 150,
) -> list[Path]:
    """Render all slides to PNG files in output_dir."""
    from ppt_agent.tools.export_tools import _find_libreoffice

    lo_path = _find_libreoffice()
    if lo_path is None:
        return []

    output_dir.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory() as tmpdir:
        tmpdir = Path(tmpdir)
        pptx_path = tmpdir / "temp.pptx"
        prs.save(str(pptx_path))

        cmd = [lo_path, "--headless", "--convert-to", "pdf", "--outdir", str(tmpdir), str(pptx_path)]
        try:
            subprocess.run(cmd, capture_output=True, timeout=120, check=True)
        except (subprocess.TimeoutExpired, subprocess.CalledProcessError):
            return []

        pdf_path = tmpdir / "temp.pdf"
        if not pdf_path.exists():
            return []

        try:
            from pdf2image import convert_from_path
            images = convert_from_path(str(pdf_path), dpi=dpi)
        except Exception:
            return []

        paths = []
        for i, img in enumerate(images):
            p = output_dir / f"slide_{i + 1:03d}.png"
            img.save(str(p), "PNG")
            paths.append(p)
        return paths
