"""Rule-based visual validator for presentations."""

from __future__ import annotations

from dataclasses import dataclass
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from pptx.presentation import Presentation
    from pptx.slide import Slide


@dataclass
class ValidationIssue:
    slide_number: int
    shape_id: int | None
    severity: str  # "error", "warning", "info"
    message: str


def validate_presentation(prs: Presentation) -> list[ValidationIssue]:
    """Run all validation rules on the presentation."""
    issues = []
    slide_width = prs.slide_width
    slide_height = prs.slide_height

    for idx, slide in enumerate(prs.slides):
        issues.extend(_validate_slide(slide, idx, slide_width, slide_height))

    return issues


def _validate_slide(
    slide: Slide,
    slide_idx: int,
    slide_width: int,
    slide_height: int,
) -> list[ValidationIssue]:
    """Validate a single slide."""
    issues = []
    slide_num = slide_idx + 1

    for shape in slide.shapes:
        # Check: element out of bounds
        if shape.left is not None and shape.width is not None:
            if shape.left + shape.width > slide_width:
                issues.append(ValidationIssue(
                    slide_num, shape.shape_id, "warning",
                    f"Shape [{shape.shape_id}] '{shape.name}' extends beyond right edge",
                ))
        if shape.top is not None and shape.height is not None:
            if shape.top + shape.height > slide_height:
                issues.append(ValidationIssue(
                    slide_num, shape.shape_id, "warning",
                    f"Shape [{shape.shape_id}] '{shape.name}' extends beyond bottom edge",
                ))

        # Check: negative position
        if shape.left is not None and shape.left < 0:
            issues.append(ValidationIssue(
                slide_num, shape.shape_id, "warning",
                f"Shape [{shape.shape_id}] '{shape.name}' has negative left position",
            ))

        # Check: text overflow (rough estimate)
        if shape.has_text_frame and shape.width and shape.height:
            text = shape.text_frame.text
            # Rough: assume 10pt font, ~7px per char width, ~14px line height
            area_chars = (shape.width / 914400 * 72 / 7) * (shape.height / 914400 * 72 / 14)
            if len(text) > area_chars * 1.2 and len(text) > 50:
                issues.append(ValidationIssue(
                    slide_num, shape.shape_id, "warning",
                    f"Shape [{shape.shape_id}] text may overflow ({len(text)} chars, est. capacity {int(area_chars)})",
                ))

        # Check: very small font
        if shape.has_text_frame:
            for para in shape.text_frame.paragraphs:
                for run in para.runs:
                    if run.font.size and run.font.size < 914400 * 14 / 72:  # < 14pt
                        issues.append(ValidationIssue(
                            slide_num, shape.shape_id, "info",
                            f"Shape [{shape.shape_id}] has small font ({run.font.size / 12700:.0f}pt)",
                        ))
                        break
                else:
                    continue
                break

    # Check: overlapping shapes
    shapes_with_bounds = []
    for shape in slide.shapes:
        if all(v is not None for v in [shape.left, shape.top, shape.width, shape.height]):
            shapes_with_bounds.append(shape)

    for i, s1 in enumerate(shapes_with_bounds):
        for s2 in shapes_with_bounds[i + 1:]:
            if _shapes_overlap(s1, s2):
                issues.append(ValidationIssue(
                    slide_num, s1.shape_id, "info",
                    f"Shape [{s1.shape_id}] overlaps with [{s2.shape_id}]",
                ))

    return issues


def _shapes_overlap(s1, s2) -> bool:
    """Check if two shapes' bounding boxes overlap."""
    l1, t1, r1, b1 = s1.left, s1.top, s1.left + s1.width, s1.top + s1.height
    l2, t2, r2, b2 = s2.left, s2.top, s2.left + s2.width, s2.top + s2.height
    return not (r1 <= l2 or r2 <= l1 or b1 <= t2 or b2 <= t1)


def format_issues(issues: list[ValidationIssue]) -> str:
    """Format validation issues as a readable string."""
    if not issues:
        return "No issues found."

    lines = [f"Found {len(issues)} issue(s):", ""]
    for issue in issues:
        icon = {"error": "❌", "warning": "⚠️", "info": "ℹ️"}.get(issue.severity, "•")
        lines.append(f"  {icon} Slide {issue.slide_number}: {issue.message}")

    return "\n".join(lines)
