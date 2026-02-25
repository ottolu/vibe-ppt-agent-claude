"""Tests for animation tools: transitions, entrance, exit, emphasis."""

from __future__ import annotations

from ppt_agent.core.session import SessionState
from ppt_agent.tools.presentation_tools import CreatePresentationTool
from ppt_agent.tools.slide_tools import AddSlideTool
from ppt_agent.tools.shape_tools import AddShapeTool
from ppt_agent.tools.animation_tools import (
    SetTransitionTool,
    AddEntranceAnimationTool,
    AddExitAnimationTool,
    AddEmphasisAnimationTool,
)


async def _make_session_with_shape():
    """Helper: create session with one slide and one shape, return (session, shape_id)."""
    session = SessionState()
    await CreatePresentationTool().execute({}, session)
    await AddSlideTool().execute({"layout_index": 6}, session)
    await AddShapeTool().execute({
        "slide_number": 1,
        "shape_type": "rectangle",
        "left": 1.0, "top": 1.0, "width": 3.0, "height": 2.0,
    }, session)
    handle = session.get_active_ppt()
    shapes = list(list(handle.prs.slides)[0].shapes)
    shape_id = shapes[0].shape_id
    return session, shape_id


class TestSetTransition:
    async def test_fade_transition(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        await AddSlideTool().execute({"layout_index": 6}, session)
        r = await SetTransitionTool().execute({
            "slide_number": 1,
            "transition_type": "fade",
        }, session)
        assert r.success
        assert "fade" in r.content

    async def test_push_transition_with_direction(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        await AddSlideTool().execute({"layout_index": 6}, session)
        r = await SetTransitionTool().execute({
            "slide_number": 1,
            "transition_type": "push",
            "direction": "right",
        }, session)
        assert r.success

    async def test_wipe_transition_with_duration(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        await AddSlideTool().execute({"layout_index": 6}, session)
        r = await SetTransitionTool().execute({
            "slide_number": 1,
            "transition_type": "wipe",
            "duration": 1.5,
        }, session)
        assert r.success
        assert "1500ms" in r.content

    async def test_transition_with_advance(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        await AddSlideTool().execute({"layout_index": 6}, session)
        r = await SetTransitionTool().execute({
            "slide_number": 1,
            "transition_type": "dissolve",
            "advance_after": 3.0,
        }, session)
        assert r.success

    async def test_all_transition_types(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        await AddSlideTool().execute({"layout_index": 6}, session)
        for t_type in ["fade", "push", "wipe", "split", "cover", "uncover", "dissolve", "cut", "random"]:
            r = await SetTransitionTool().execute({
                "slide_number": 1,
                "transition_type": t_type,
            }, session)
            assert r.success, f"Failed for transition type: {t_type}"

    async def test_invalid_slide(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        r = await SetTransitionTool().execute({
            "slide_number": 99,
            "transition_type": "fade",
        }, session)
        assert r.is_error

    async def test_no_presentation(self):
        session = SessionState()
        r = await SetTransitionTool().execute({
            "slide_number": 1,
            "transition_type": "fade",
        }, session)
        assert r.is_error


class TestEntranceAnimation:
    async def test_appear(self):
        session, shape_id = await _make_session_with_shape()
        r = await AddEntranceAnimationTool().execute({
            "shape_id": shape_id,
            "effect": "appear",
        }, session)
        assert r.success

    async def test_fade_in(self):
        session, shape_id = await _make_session_with_shape()
        r = await AddEntranceAnimationTool().execute({
            "shape_id": shape_id,
            "effect": "fade_in",
            "duration": 1.0,
        }, session)
        assert r.success

    async def test_fly_in_with_direction(self):
        session, shape_id = await _make_session_with_shape()
        r = await AddEntranceAnimationTool().execute({
            "shape_id": shape_id,
            "effect": "fly_in",
            "direction": "left",
        }, session)
        assert r.success

    async def test_all_entrance_effects(self):
        for effect in ["appear", "fade_in", "fly_in", "wipe", "zoom_in", "bounce"]:
            session, shape_id = await _make_session_with_shape()
            r = await AddEntranceAnimationTool().execute({
                "shape_id": shape_id,
                "effect": effect,
            }, session)
            assert r.success, f"Failed for entrance effect: {effect}"

    async def test_with_trigger_after_previous(self):
        session, shape_id = await _make_session_with_shape()
        r = await AddEntranceAnimationTool().execute({
            "shape_id": shape_id,
            "effect": "fade_in",
            "trigger": "after_previous",
            "delay": 0.5,
        }, session)
        assert r.success

    async def test_invalid_shape_id(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        await AddSlideTool().execute({"layout_index": 6}, session)
        r = await AddEntranceAnimationTool().execute({
            "shape_id": 99999,
            "effect": "fade_in",
        }, session)
        assert r.is_error


class TestExitAnimation:
    async def test_disappear(self):
        session, shape_id = await _make_session_with_shape()
        r = await AddExitAnimationTool().execute({
            "shape_id": shape_id,
            "effect": "disappear",
        }, session)
        assert r.success

    async def test_fade_out(self):
        session, shape_id = await _make_session_with_shape()
        r = await AddExitAnimationTool().execute({
            "shape_id": shape_id,
            "effect": "fade_out",
            "duration": 0.8,
        }, session)
        assert r.success

    async def test_fly_out_with_direction(self):
        session, shape_id = await _make_session_with_shape()
        r = await AddExitAnimationTool().execute({
            "shape_id": shape_id,
            "effect": "fly_out",
            "direction": "right",
        }, session)
        assert r.success

    async def test_all_exit_effects(self):
        for effect in ["disappear", "fade_out", "fly_out", "wipe_out", "zoom_out", "shrink"]:
            session, shape_id = await _make_session_with_shape()
            r = await AddExitAnimationTool().execute({
                "shape_id": shape_id,
                "effect": effect,
            }, session)
            assert r.success, f"Failed for exit effect: {effect}"

    async def test_invalid_shape_id(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        await AddSlideTool().execute({"layout_index": 6}, session)
        r = await AddExitAnimationTool().execute({
            "shape_id": 99999,
            "effect": "fade_out",
        }, session)
        assert r.is_error


class TestEmphasisAnimation:
    async def test_pulse(self):
        session, shape_id = await _make_session_with_shape()
        r = await AddEmphasisAnimationTool().execute({
            "shape_id": shape_id,
            "effect": "pulse",
        }, session)
        assert r.success

    async def test_spin(self):
        session, shape_id = await _make_session_with_shape()
        r = await AddEmphasisAnimationTool().execute({
            "shape_id": shape_id,
            "effect": "spin",
            "duration": 1.0,
        }, session)
        assert r.success

    async def test_grow_shrink(self):
        session, shape_id = await _make_session_with_shape()
        r = await AddEmphasisAnimationTool().execute({
            "shape_id": shape_id,
            "effect": "grow_shrink",
        }, session)
        assert r.success

    async def test_all_emphasis_effects(self):
        for effect in ["pulse", "spin", "grow_shrink", "color_change", "teeter"]:
            session, shape_id = await _make_session_with_shape()
            r = await AddEmphasisAnimationTool().execute({
                "shape_id": shape_id,
                "effect": effect,
            }, session)
            assert r.success, f"Failed for emphasis effect: {effect}"

    async def test_invalid_shape_id(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        await AddSlideTool().execute({"layout_index": 6}, session)
        r = await AddEmphasisAnimationTool().execute({
            "shape_id": 99999,
            "effect": "pulse",
        }, session)
        assert r.is_error
