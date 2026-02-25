"""Session state management — PPTHandle + SessionState + Undo/Redo."""

from __future__ import annotations

import io
from dataclasses import dataclass, field
from pathlib import Path
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from pptx import Presentation

from pptx import Presentation as _Presentation


@dataclass
class PPTHandle:
    """Wraps an open PPT file with metadata and shape index."""
    prs: Presentation
    source_path: Path | None = None
    save_path: Path | None = None
    dirty: bool = False
    shape_index: dict[int, tuple[int, object]] = field(default_factory=dict)

    def rebuild_index(self):
        """Rebuild shape_id -> (slide_idx, shape) index."""
        self.shape_index.clear()
        for slide_idx, slide in enumerate(self.prs.slides):
            for shape in slide.shapes:
                self.shape_index[shape.shape_id] = (slide_idx, shape)

    def get_shape(self, shape_id: int):
        """Look up a shape by its ID. Returns (slide_idx, shape) or None."""
        return self.shape_index.get(shape_id)

    def get_slide(self, slide_idx: int):
        """Get slide by 0-based index."""
        slides = list(self.prs.slides)
        if 0 <= slide_idx < len(slides):
            return slides[slide_idx]
        return None

    @property
    def slide_count(self) -> int:
        return len(self.prs.slides)


class SessionState:
    """Manages the entire session state including undo/redo."""

    def __init__(self, max_undo: int = 20):
        self.active_ppt: PPTHandle | None = None
        self._undo_stack: list[bytes] = []
        self._redo_stack: list[bytes] = []
        self.max_undo = max_undo

    def has_active_ppt(self) -> bool:
        return self.active_ppt is not None

    def get_active_ppt(self) -> PPTHandle:
        if self.active_ppt is None:
            raise RuntimeError("No presentation is currently open")
        return self.active_ppt

    def open_ppt(self, path: Path) -> PPTHandle:
        """Open a .pptx file and set it as active.

        Validates file existence, extension, and parsability before opening.
        """
        if not path.exists():
            raise FileNotFoundError(f"File not found: {path}")
        if path.suffix.lower() not in (".pptx",):
            raise ValueError(f"Unsupported file type '{path.suffix}'. Only .pptx files are supported.")
        try:
            prs = _Presentation(str(path))
        except Exception as e:
            raise ValueError(f"Cannot open '{path.name}': file appears to be corrupted or is not a valid .pptx file. ({e})")
        self.active_ppt = PPTHandle(prs=prs, source_path=path, save_path=path)
        self.active_ppt.rebuild_index()
        self._undo_stack.clear()
        self._redo_stack.clear()
        return self.active_ppt

    def new_ppt(self) -> PPTHandle:
        """Create a new blank presentation."""
        prs = _Presentation()
        self.active_ppt = PPTHandle(prs=prs)
        self.active_ppt.rebuild_index()
        self._undo_stack.clear()
        self._redo_stack.clear()
        return self.active_ppt

    def snapshot(self):
        """Save a snapshot before mutation (for undo)."""
        if self.active_ppt is None:
            return
        buf = io.BytesIO()
        self.active_ppt.prs.save(buf)
        self._undo_stack.append(buf.getvalue())
        self._redo_stack.clear()
        if len(self._undo_stack) > self.max_undo:
            self._undo_stack.pop(0)

    def undo(self) -> bool:
        """Undo the last mutation. Returns True if successful."""
        if not self._undo_stack or self.active_ppt is None:
            return False
        # Save current state to redo stack
        buf = io.BytesIO()
        self.active_ppt.prs.save(buf)
        self._redo_stack.append(buf.getvalue())
        # Restore previous state
        prev = self._undo_stack.pop()
        self.active_ppt.prs = _Presentation(io.BytesIO(prev))
        self.active_ppt.rebuild_index()
        return True

    def redo(self) -> bool:
        """Redo the last undone mutation. Returns True if successful."""
        if not self._redo_stack or self.active_ppt is None:
            return False
        buf = io.BytesIO()
        self.active_ppt.prs.save(buf)
        self._undo_stack.append(buf.getvalue())
        nxt = self._redo_stack.pop()
        self.active_ppt.prs = _Presentation(io.BytesIO(nxt))
        self.active_ppt.rebuild_index()
        return True

    def save(self, path: Path | None = None) -> Path:
        """Save the active presentation."""
        handle = self.get_active_ppt()
        save_path = path or handle.save_path or handle.source_path
        if save_path is None:
            raise ValueError("No save path specified and no source path available")
        handle.prs.save(str(save_path))
        handle.save_path = save_path
        handle.dirty = False
        return save_path
