"""Tests for layout tools: background, lines, speaker notes, duplicate."""

from __future__ import annotations

from ppt_agent.core.session import SessionState
from ppt_agent.tools.presentation_tools import CreatePresentationTool
from ppt_agent.tools.slide_tools import AddSlideTool
from ppt_agent.tools.layout_tools import (
    SetSlideBackgroundTool,
    AddLineTool,
    SetSpeakerNotesTool,
    DuplicateSlideTool,
)


async def _make_session():
    session = SessionState()
    await CreatePresentationTool().execute({}, session)
    await AddSlideTool().execute({"layout_index": 6}, session)
    return session


class TestSetSlideBackground:
    async def test_solid_color(self):
        session = await _make_session()
        r = await SetSlideBackgroundTool().execute({
            "slide_number": 1,
            "color": "#0F1B2D",
        }, session)
        assert r.success
        assert "background" in r.content.lower()

    async def test_gradient(self):
        session = await _make_session()
        r = await SetSlideBackgroundTool().execute({
            "slide_number": 1,
            "gradient_from": "#1B2A4A",
            "gradient_to": "#0F1B2D",
        }, session)
        assert r.success
        assert "gradient" in r.content.lower()

    async def test_gradient_with_angle(self):
        session = await _make_session()
        r = await SetSlideBackgroundTool().execute({
            "slide_number": 1,
            "gradient_from": "#FF0000",
            "gradient_to": "#0000FF",
            "gradient_angle": 45,
        }, session)
        assert r.success

    async def test_no_color_specified(self):
        session = await _make_session()
        r = await SetSlideBackgroundTool().execute({
            "slide_number": 1,
        }, session)
        assert r.is_error

    async def test_invalid_slide(self):
        session = await _make_session()
        r = await SetSlideBackgroundTool().execute({
            "slide_number": 99,
            "color": "#000000",
        }, session)
        assert r.is_error


class TestAddLine:
    async def test_basic_line(self):
        session = await _make_session()
        r = await AddLineTool().execute({
            "slide_number": 1,
            "start_x": 1.0,
            "start_y": 3.0,
            "end_x": 12.0,
            "end_y": 3.0,
        }, session)
        assert r.success

    async def test_line_with_color_and_width(self):
        session = await _make_session()
        r = await AddLineTool().execute({
            "slide_number": 1,
            "start_x": 0.75,
            "start_y": 1.2,
            "end_x": 3.0,
            "end_y": 1.2,
            "color": "#3B82F6",
            "width": 2.0,
        }, session)
        assert r.success

    async def test_invalid_slide(self):
        session = await _make_session()
        r = await AddLineTool().execute({
            "slide_number": 99,
            "start_x": 0, "start_y": 0,
            "end_x": 1, "end_y": 1,
        }, session)
        assert r.is_error


class TestSetSpeakerNotes:
    async def test_set_notes(self):
        session = await _make_session()
        r = await SetSpeakerNotesTool().execute({
            "slide_number": 1,
            "notes": "Remember to mention the key metrics here.",
        }, session)
        assert r.success

        slide = list(session.get_active_ppt().prs.slides)[0]
        assert "key metrics" in slide.notes_slide.notes_text_frame.text

    async def test_invalid_slide(self):
        session = await _make_session()
        r = await SetSpeakerNotesTool().execute({
            "slide_number": 99,
            "notes": "test",
        }, session)
        assert r.is_error


class TestDuplicateSlide:
    async def test_duplicate(self):
        session = await _make_session()
        assert session.get_active_ppt().slide_count == 1
        r = await DuplicateSlideTool().execute({
            "slide_number": 1,
        }, session)
        assert r.success
        assert session.get_active_ppt().slide_count == 2

    async def test_invalid_slide(self):
        session = await _make_session()
        r = await DuplicateSlideTool().execute({
            "slide_number": 99,
        }, session)
        assert r.is_error
