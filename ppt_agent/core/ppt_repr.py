"""PPT three-layer representation — outline / detail / internal."""

from __future__ import annotations

from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from pptx.presentation import Presentation
    from pptx.slide import Slide
    from pptx.shapes.base import BaseShape

from pptx.util import Inches, Pt, Emu
from pptx.enum.shapes import MSO_SHAPE_TYPE


def _emu_to_inches(emu: int | None) -> str:
    if emu is None:
        return "?"
    return f"{emu / 914400:.2f}\""


def _shape_type_label(shape) -> str:
    """Human-readable shape type."""
    if shape.has_chart:
        return "chart"
    if shape.has_table:
        return "table"
    if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
        return "picture"
    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        return "group"
    if shape.shape_type == MSO_SHAPE_TYPE.PLACEHOLDER:
        return "placeholder"
    if hasattr(shape, "text_frame"):
        return "textbox"
    return "shape"


def _layout_name(slide: Slide) -> str:
    try:
        return slide.slide_layout.name
    except Exception:
        return "Unknown"


def _truncate(text: str, max_len: int = 80) -> str:
    text = text.replace("\n", " ").strip()
    if len(text) > max_len:
        return text[:max_len] + "..."
    return text


# ── L0: Outline ──────────────────────────────────────────────

def generate_outline(prs: Presentation) -> str:
    """Generate L0 outline — compact overview of the entire presentation."""
    width = _emu_to_inches(prs.slide_width)
    height = _emu_to_inches(prs.slide_height)
    slide_count = len(prs.slides)

    lines = [
        f"Presentation: {width} × {height}",
        f"Slides: {slide_count}",
        "---",
    ]

    for idx, slide in enumerate(prs.slides):
        layout = _layout_name(slide)
        # Try to get slide title
        title = ""
        if slide.shapes.title:
            title = _truncate(slide.shapes.title.text, 60)

        # Count shape types
        type_counts: dict[str, int] = {}
        for shape in slide.shapes:
            label = _shape_type_label(shape)
            type_counts[label] = type_counts.get(label, 0) + 1

        shape_summary = ", ".join(f"{v} {k}" for k, v in type_counts.items())

        line = f"Slide {idx + 1} [{layout}]"
        if title:
            line += f": {title}"
        lines.append(line)
        if shape_summary:
            lines.append(f"  Shapes: {shape_summary}")

    return "\n".join(lines)


# ── L1: Slide Detail ─────────────────────────────────────────

def generate_slide_detail(slide: Slide, slide_idx: int) -> str:
    """Generate L1 detail — full description of a single slide."""
    layout = _layout_name(slide)

    # Notes
    notes = ""
    if slide.has_notes_slide:
        notes_tf = slide.notes_slide.notes_text_frame
        if notes_tf and notes_tf.text.strip():
            notes = _truncate(notes_tf.text, 200)

    lines = [
        f"## Slide {slide_idx + 1} Detail",
        f"Layout: {layout}",
        f"Notes: {notes or '(none)'}",
        "",
        f"### Shapes ({len(slide.shapes)} total):",
    ]

    for shape in slide.shapes:
        lines.append(_describe_shape(shape))

    return "\n".join(lines)


def _describe_shape(shape) -> str:
    """Describe a single shape for L1 detail."""
    sid = shape.shape_id
    stype = _shape_type_label(shape)
    name = shape.name or ""
    left = _emu_to_inches(shape.left)
    top = _emu_to_inches(shape.top)
    w = _emu_to_inches(shape.width)
    h = _emu_to_inches(shape.height)

    line = f"  [{sid}] {stype} name=\"{name}\" pos=({left}, {top}, {w}×{h})"

    # Add type-specific info
    if hasattr(shape, "text_frame") and shape.has_text_frame:
        text = _truncate(shape.text_frame.text, 100)
        if text:
            line += f"\n      text: \"{text}\""

    if shape.has_chart:
        chart = shape.chart
        line += f"\n      chart_type: {chart.chart_type}"

    if shape.has_table:
        table = shape.table
        line += f"\n      table: {table.rows.__len__()} rows × {len(table.columns)} cols"

    return line
