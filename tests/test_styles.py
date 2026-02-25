"""Tests for shape style and text formatting enhancements."""

from __future__ import annotations

from ppt_agent.core.session import SessionState
from ppt_agent.tools.presentation_tools import CreatePresentationTool
from ppt_agent.tools.slide_tools import AddSlideTool
from ppt_agent.tools.shape_tools import AddShapeTool, SetShapeStyleTool
from ppt_agent.tools.text_tools import SetShapeTextTool, AddTextboxTool


async def _make_session_with_shape():
    session = SessionState()
    await CreatePresentationTool().execute({}, session)
    await AddSlideTool().execute({"layout_index": 6}, session)
    await AddShapeTool().execute({
        "slide_number": 1,
        "shape_type": "rectangle",
        "left": 1.0, "top": 1.0, "width": 3.0, "height": 2.0,
        "fill_color": "#4472C4",
    }, session)
    handle = session.get_active_ppt()
    shapes = list(list(handle.prs.slides)[0].shapes)
    shape_id = shapes[0].shape_id
    return session, shape_id


class TestRotation:
    async def test_set_rotation(self):
        session, shape_id = await _make_session_with_shape()
        r = await SetShapeStyleTool().execute({
            "shape_id": shape_id,
            "rotation": 45,
        }, session)
        assert r.success
        assert "rotation=45" in r.content

    async def test_rotation_zero(self):
        session, shape_id = await _make_session_with_shape()
        r = await SetShapeStyleTool().execute({
            "shape_id": shape_id,
            "rotation": 0,
        }, session)
        assert r.success


class TestOpacity:
    async def test_set_opacity(self):
        session, shape_id = await _make_session_with_shape()
        r = await SetShapeStyleTool().execute({
            "shape_id": shape_id,
            "opacity": 50,
        }, session)
        assert r.success
        assert "opacity=50" in r.content

    async def test_full_opacity(self):
        session, shape_id = await _make_session_with_shape()
        r = await SetShapeStyleTool().execute({
            "shape_id": shape_id,
            "opacity": 100,
        }, session)
        assert r.success


class TestShadow:
    async def test_default_shadow(self):
        session, shape_id = await _make_session_with_shape()
        r = await SetShapeStyleTool().execute({
            "shape_id": shape_id,
            "shadow": {},
        }, session)
        assert r.success
        assert "shadow" in r.content

    async def test_custom_shadow(self):
        session, shape_id = await _make_session_with_shape()
        r = await SetShapeStyleTool().execute({
            "shape_id": shape_id,
            "shadow": {
                "type": "outer",
                "color": "#333333",
                "blur": 6,
                "offset_x": 4,
                "offset_y": 4,
                "opacity": 40,
            },
        }, session)
        assert r.success

    async def test_inner_shadow(self):
        session, shape_id = await _make_session_with_shape()
        r = await SetShapeStyleTool().execute({
            "shape_id": shape_id,
            "shadow": {"type": "inner"},
        }, session)
        assert r.success


class TestGradientFill:
    async def test_gradient(self):
        session, shape_id = await _make_session_with_shape()
        r = await SetShapeStyleTool().execute({
            "shape_id": shape_id,
            "gradient_fill": {
                "color_from": "#FF0000",
                "color_to": "#0000FF",
            },
        }, session)
        assert r.success
        assert "gradient" in r.content

    async def test_gradient_with_angle(self):
        session, shape_id = await _make_session_with_shape()
        r = await SetShapeStyleTool().execute({
            "shape_id": shape_id,
            "gradient_fill": {
                "color_from": "#1B2A4A",
                "color_to": "#0F1B2D",
                "angle": 45,
            },
        }, session)
        assert r.success


class TestZOrder:
    async def test_bring_to_front(self):
        session, shape_id = await _make_session_with_shape()
        await AddShapeTool().execute({
            "slide_number": 1,
            "shape_type": "oval",
            "left": 2.0, "top": 2.0, "width": 2.0, "height": 2.0,
        }, session)
        r = await SetShapeStyleTool().execute({
            "shape_id": shape_id,
            "z_order": "bring_to_front",
        }, session)
        assert r.success

    async def test_send_to_back(self):
        session, shape_id = await _make_session_with_shape()
        r = await SetShapeStyleTool().execute({
            "shape_id": shape_id,
            "z_order": "send_to_back",
        }, session)
        assert r.success

    async def test_all_z_orders(self):
        for z in ["bring_to_front", "send_to_back", "bring_forward", "send_backward"]:
            session, shape_id = await _make_session_with_shape()
            r = await SetShapeStyleTool().execute({
                "shape_id": shape_id,
                "z_order": z,
            }, session)
            assert r.success, f"Failed for z_order: {z}"


class TestLineDashStyle:
    async def test_dash(self):
        session, shape_id = await _make_session_with_shape()
        r = await SetShapeStyleTool().execute({
            "shape_id": shape_id,
            "line_color": "#000000",
            "line_dash_style": "dash",
        }, session)
        assert r.success
        assert "dash" in r.content

    async def test_all_dash_styles(self):
        for style in ["solid", "dash", "dot", "dash_dot", "long_dash"]:
            session, shape_id = await _make_session_with_shape()
            r = await SetShapeStyleTool().execute({
                "shape_id": shape_id,
                "line_dash_style": style,
            }, session)
            assert r.success, f"Failed for dash style: {style}"


class TestCombinedStyles:
    async def test_multiple_styles(self):
        session, shape_id = await _make_session_with_shape()
        r = await SetShapeStyleTool().execute({
            "shape_id": shape_id,
            "fill_color": "#FF0000",
            "rotation": 15,
            "shadow": {"blur": 4},
        }, session)
        assert r.success

    async def test_no_changes(self):
        session, shape_id = await _make_session_with_shape()
        r = await SetShapeStyleTool().execute({
            "shape_id": shape_id,
        }, session)
        assert r.is_error

    async def test_invalid_shape(self):
        session, _ = await _make_session_with_shape()
        r = await SetShapeStyleTool().execute({
            "shape_id": 99999,
            "fill_color": "#FF0000",
        }, session)
        assert r.is_error


class TestTextUnderline:
    async def test_underline_set_text(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        await AddSlideTool().execute({"layout_index": 6}, session)
        await AddTextboxTool().execute({
            "slide_number": 1,
            "left": 1.0, "top": 1.0, "width": 5.0, "height": 1.0,
            "text": "Underlined text",
        }, session)
        handle = session.get_active_ppt()
        shapes = list(list(handle.prs.slides)[0].shapes)
        shape_id = shapes[0].shape_id

        r = await SetShapeTextTool().execute({
            "shape_id": shape_id,
            "text": "Now underlined",
            "underline": True,
        }, session)
        assert r.success

    async def test_underline_add_textbox(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        await AddSlideTool().execute({"layout_index": 6}, session)
        r = await AddTextboxTool().execute({
            "slide_number": 1,
            "left": 1.0, "top": 1.0, "width": 5.0, "height": 1.0,
            "text": "Underlined",
            "underline": True,
        }, session)
        assert r.success


class TestTextStrikethrough:
    async def test_strikethrough_set_text(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        await AddSlideTool().execute({"layout_index": 6}, session)
        await AddTextboxTool().execute({
            "slide_number": 1,
            "left": 1.0, "top": 1.0, "width": 5.0, "height": 1.0,
            "text": "Original",
        }, session)
        handle = session.get_active_ppt()
        shapes = list(list(handle.prs.slides)[0].shapes)
        shape_id = shapes[0].shape_id

        r = await SetShapeTextTool().execute({
            "shape_id": shape_id,
            "text": "Struck through",
            "strikethrough": True,
        }, session)
        assert r.success

    async def test_strikethrough_add_textbox(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        await AddSlideTool().execute({"layout_index": 6}, session)
        r = await AddTextboxTool().execute({
            "slide_number": 1,
            "left": 1.0, "top": 1.0, "width": 5.0, "height": 1.0,
            "text": "Struck",
            "strikethrough": True,
        }, session)
        assert r.success
