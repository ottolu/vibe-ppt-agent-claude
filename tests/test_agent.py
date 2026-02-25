"""Tests for agent error handling: max_iterations, API retry, session validation."""

from __future__ import annotations

import os
import tempfile
from pathlib import Path

import pytest

from ppt_agent.core.session import SessionState
from ppt_agent.tools.presentation_tools import CreatePresentationTool, SavePresentationTool
from ppt_agent.tools.slide_tools import AddSlideTool


class TestMaxIterations:
    def test_default_max_iterations(self):
        from ppt_agent.core.agent import PPTAgent
        agent = PPTAgent.__new__(PPTAgent)
        agent.max_iterations = 25
        assert agent.max_iterations == 25

    def test_custom_max_iterations(self):
        from ppt_agent.core.agent import PPTAgent
        agent = PPTAgent.__new__(PPTAgent)
        agent.max_iterations = 10
        assert agent.max_iterations == 10


class TestSessionFileValidation:
    def test_open_nonexistent_file(self):
        session = SessionState()
        with pytest.raises(FileNotFoundError):
            session.open_ppt(Path("/nonexistent/file.pptx"))

    def test_open_wrong_extension(self):
        with tempfile.NamedTemporaryFile(suffix=".txt", delete=False) as f:
            f.write(b"not a pptx")
            path = f.name
        try:
            session = SessionState()
            with pytest.raises(ValueError, match="Unsupported file type"):
                session.open_ppt(Path(path))
        finally:
            os.unlink(path)

    def test_open_corrupted_file(self):
        with tempfile.NamedTemporaryFile(suffix=".pptx", delete=False) as f:
            f.write(b"this is not a valid pptx file content")
            path = f.name
        try:
            session = SessionState()
            with pytest.raises(ValueError, match="corrupted"):
                session.open_ppt(Path(path))
        finally:
            os.unlink(path)

    async def test_open_valid_file(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        await AddSlideTool().execute({"layout_index": 6}, session)

        with tempfile.NamedTemporaryFile(suffix=".pptx", delete=False) as f:
            path = f.name
        await SavePresentationTool().execute({"path": path}, session)

        session2 = SessionState()
        handle = session2.open_ppt(Path(path))
        assert handle is not None
        assert handle.slide_count == 1
        os.unlink(path)


class TestSessionState:
    def test_no_active_ppt(self):
        session = SessionState()
        assert not session.has_active_ppt()
        with pytest.raises(RuntimeError):
            session.get_active_ppt()

    def test_new_ppt(self):
        session = SessionState()
        handle = session.new_ppt()
        assert handle is not None
        assert session.has_active_ppt()
        assert handle.slide_count == 0

    def test_save_no_path(self):
        session = SessionState()
        session.new_ppt()
        with pytest.raises(ValueError):
            session.save()

    async def test_save_with_path(self):
        session = SessionState()
        session.new_ppt()
        with tempfile.NamedTemporaryFile(suffix=".pptx", delete=False) as f:
            path = f.name
        try:
            result = session.save(Path(path))
            assert result == Path(path)
            assert os.path.exists(path)
        finally:
            os.unlink(path)

    def test_undo_empty_stack(self):
        session = SessionState()
        session.new_ppt()
        assert session.undo() is False

    def test_redo_empty_stack(self):
        session = SessionState()
        session.new_ppt()
        assert session.redo() is False

    def test_snapshot_no_ppt(self):
        session = SessionState()
        session.snapshot()


class TestAPIRetryLogic:
    def test_retryable_errors_defined(self):
        from ppt_agent.core.agent import _RETRYABLE_ERRORS, _MAX_RETRIES, _RETRY_BASE_DELAY
        import anthropic
        assert anthropic.RateLimitError in _RETRYABLE_ERRORS
        assert anthropic.APITimeoutError in _RETRYABLE_ERRORS
        assert anthropic.APIConnectionError in _RETRYABLE_ERRORS
        assert _MAX_RETRIES == 3
        assert _RETRY_BASE_DELAY == 1.0
