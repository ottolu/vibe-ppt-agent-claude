"""Terminal image display — supports iTerm2, Kitty, and Sixel protocols."""

from __future__ import annotations

import base64
import os
import sys
from pathlib import Path


def detect_protocol() -> str:
    """Detect the best image display protocol for the current terminal."""
    term = os.environ.get("TERM_PROGRAM", "")
    term_env = os.environ.get("TERM", "")

    if term == "iTerm.app" or os.environ.get("ITERM_SESSION_ID"):
        return "iterm2"
    if term == "WezTerm":
        return "iterm2"
    if os.environ.get("KITTY_WINDOW_ID"):
        return "kitty"
    if "sixel" in term_env.lower():
        return "sixel"

    # Fallback: no inline image support
    return "none"


def display_image(image_path: Path, width: int | None = None) -> bool:
    """Display an image in the terminal. Returns True if successful."""
    protocol = detect_protocol()

    if protocol == "iterm2":
        return _display_iterm2(image_path, width)
    elif protocol == "kitty":
        return _display_kitty(image_path, width)
    elif protocol == "sixel":
        return _display_sixel(image_path, width)
    else:
        print(f"  [Preview saved to: {image_path}]")
        return False


def _display_iterm2(image_path: Path, width: int | None = None) -> bool:
    """Display image using iTerm2 inline image protocol."""
    try:
        data = image_path.read_bytes()
        b64 = base64.b64encode(data).decode("ascii")
        size_str = f";size={len(data)}"
        width_str = f";width={width}px" if width else ""
        osc = f"\033]1337;File=inline=1{size_str}{width_str}:{b64}\a"
        sys.stdout.write(osc)
        sys.stdout.write("\n")
        sys.stdout.flush()
        return True
    except Exception:
        return False


def _display_kitty(image_path: Path, width: int | None = None) -> bool:
    """Display image using Kitty graphics protocol."""
    try:
        data = image_path.read_bytes()
        b64 = base64.b64encode(data).decode("ascii")

        # Send in chunks of 4096
        chunk_size = 4096
        chunks = [b64[i:i + chunk_size] for i in range(0, len(b64), chunk_size)]

        for i, chunk in enumerate(chunks):
            m = 1 if i < len(chunks) - 1 else 0
            if i == 0:
                sys.stdout.write(f"\033_Ga=T,f=100,m={m};{chunk}\033\\")
            else:
                sys.stdout.write(f"\033_Gm={m};{chunk}\033\\")

        sys.stdout.write("\n")
        sys.stdout.flush()
        return True
    except Exception:
        return False


def _display_sixel(image_path: Path, width: int | None = None) -> bool:
    """Display image using Sixel protocol (requires pillow)."""
    try:
        from PIL import Image

        img = Image.open(image_path)
        if width:
            ratio = width / img.width
            img = img.resize((width, int(img.height * ratio)))

        # Simple sixel encoding — for basic support
        # Full sixel encoding is complex; this is a minimal implementation
        print(f"  [Sixel display not fully implemented. Preview saved to: {image_path}]")
        return False
    except Exception:
        return False
