"""Color conversion utilities."""

from __future__ import annotations

from pptx.dml.color import RGBColor


def parse_color(color_str: str) -> RGBColor:
    """Parse a hex color string like '#FF0000' or 'FF0000' into RGBColor."""
    color_str = color_str.strip().lstrip("#")
    if len(color_str) != 6:
        raise ValueError(f"Invalid hex color: '{color_str}'. Expected 6 hex digits.")
    r = int(color_str[0:2], 16)
    g = int(color_str[2:4], 16)
    b = int(color_str[4:6], 16)
    return RGBColor(r, g, b)


def rgb_to_hex(color: RGBColor) -> str:
    """Convert RGBColor to hex string like '#FF0000'."""
    return f"#{color[0]:02X}{color[1]:02X}{color[2]:02X}"


def contrast_ratio(fg: tuple[int, int, int], bg: tuple[int, int, int]) -> float:
    """Calculate WCAG contrast ratio between two RGB colors."""
    def relative_luminance(rgb):
        vals = []
        for c in rgb:
            s = c / 255.0
            if s <= 0.03928:
                vals.append(s / 12.92)
            else:
                vals.append(((s + 0.055) / 1.055) ** 2.4)
        return 0.2126 * vals[0] + 0.7152 * vals[1] + 0.0722 * vals[2]

    l1 = relative_luminance(fg)
    l2 = relative_luminance(bg)
    lighter = max(l1, l2)
    darker = min(l1, l2)
    return (lighter + 0.05) / (darker + 0.05)
