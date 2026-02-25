"""Basic integration tests for PPTAgent tools."""

from __future__ import annotations

import os
import tempfile
from pathlib import Path

from ppt_agent.core.session import SessionState
from ppt_agent.tools.presentation_tools import (
    CreatePresentationTool,
    OpenPresentationTool,
    SavePresentationTool,
)
from ppt_agent.tools.slide_tools import (
    AddSlideTool,
    DeleteSlideTool,
    InspectSlideTool,
    ReorderSlidesTool,
)
from ppt_agent.tools.text_tools import AddTextboxTool, SetShapeTextTool, FindReplaceTool
from ppt_agent.tools.shape_tools import AddShapeTool, DeleteShapeTool, MoveResizeShapeTool
from ppt_agent.tools.chart_tools import AddNativeChartTool
from ppt_agent.tools.table_tools import AddTableTool, UpdateTableTool
from ppt_agent.core.ppt_repr import generate_outline, generate_slide_detail
from ppt_agent.preview.validator import validate_presentation
from ppt_agent.utils.color_utils import parse_color, rgb_to_hex, contrast_ratio


class TestPresentationTools:
    async def test_create_and_save(self):
        session = SessionState()
        r = await CreatePresentationTool().execute({}, session)
        assert r.success
        assert session.has_active_ppt()
        assert session.get_active_ppt().slide_count == 0

        with tempfile.NamedTemporaryFile(suffix=".pptx", delete=False) as f:
            path = f.name
        try:
            r = await SavePresentationTool().execute({"path": path}, session)
            assert r.success
            assert os.path.exists(path)
        finally:
            os.unlink(path)

    async def test_open(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        await AddSlideTool().execute({"layout_index": 6}, session)

        with tempfile.NamedTemporaryFile(suffix=".pptx", delete=False) as f:
            path = f.name
        await SavePresentationTool().execute({"path": path}, session)

        session2 = SessionState()
        r = await OpenPresentationTool().execute({"path": path}, session2)
        assert r.success
        assert session2.get_active_ppt().slide_count == 1
        os.unlink(path)


class TestSlideTools:
    async def test_add_slide(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        r = await AddSlideTool().execute({"layout_index": 6}, session)
        assert r.success
        assert session.get_active_ppt().slide_count == 1

    async def test_add_multiple_slides(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        for _ in range(3):
            await AddSlideTool().execute({"layout_index": 6}, session)
        assert session.get_active_ppt().slide_count == 3

    async def test_inspect_slide(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        await AddSlideTool().execute({"layout_index": 6}, session)
        r = await InspectSlideTool().execute({"slide_number": 1}, session)
        assert r.success
        assert "Slide 1 Detail" in r.content

    async def test_inspect_invalid_slide(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        r = await InspectSlideTool().execute({"slide_number": 99}, session)
        assert r.is_error


class TestTextTools:
    async def test_add_textbox(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        await AddSlideTool().execute({"layout_index": 6}, session)
        r = await AddTextboxTool().execute({
            "slide_number": 1,
            "left": 1.0, "top": 1.0, "width": 5.0, "height": 1.0,
            "text": "Hello World",
        }, session)
        assert r.success

    async def test_find_replace(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        await AddSlideTool().execute({"layout_index": 6}, session)
        await AddTextboxTool().execute({
            "slide_number": 1,
            "left": 1.0, "top": 1.0, "width": 5.0, "height": 1.0,
            "text": "Hello World",
        }, session)
        r = await FindReplaceTool().execute({
            "find": "World",
            "replace": "PPTAgent",
        }, session)
        assert r.success
        assert "1 occurrence" in r.content


class TestShapeTools:
    async def test_add_shape(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        await AddSlideTool().execute({"layout_index": 6}, session)
        r = await AddShapeTool().execute({
            "slide_number": 1,
            "shape_type": "rectangle",
            "left": 1.0, "top": 1.0, "width": 3.0, "height": 2.0,
            "fill_color": "#FF0000",
        }, session)
        assert r.success

    async def test_delete_shape(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        await AddSlideTool().execute({"layout_index": 6}, session)
        await AddShapeTool().execute({
            "slide_number": 1,
            "shape_type": "oval",
            "left": 1.0, "top": 1.0, "width": 2.0, "height": 2.0,
        }, session)
        handle = session.get_active_ppt()
        shapes = list(list(handle.prs.slides)[0].shapes)
        shape_id = shapes[0].shape_id
        r = await DeleteShapeTool().execute({"shape_id": shape_id}, session)
        assert r.success


class TestChartTools:
    async def test_add_column_chart(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        await AddSlideTool().execute({"layout_index": 6}, session)
        r = await AddNativeChartTool().execute({
            "slide_number": 1,
            "chart_type": "column_clustered",
            "left": 1.0, "top": 1.0, "width": 6.0, "height": 4.0,
            "categories": ["A", "B", "C"],
            "series": [{"name": "S1", "values": [10, 20, 30]}],
        }, session)
        assert r.success

    async def test_add_pie_chart(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        await AddSlideTool().execute({"layout_index": 6}, session)
        r = await AddNativeChartTool().execute({
            "slide_number": 1,
            "chart_type": "pie",
            "left": 1.0, "top": 1.0, "width": 5.0, "height": 5.0,
            "categories": ["X", "Y", "Z"],
            "series": [{"name": "Data", "values": [40, 35, 25]}],
        }, session)
        assert r.success


class TestTableTools:
    async def test_add_table(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        await AddSlideTool().execute({"layout_index": 6}, session)
        r = await AddTableTool().execute({
            "slide_number": 1,
            "left": 1.0, "top": 1.0, "width": 6.0, "height": 3.0,
            "headers": ["Name", "Value"],
            "rows": [["A", "100"], ["B", "200"]],
        }, session)
        assert r.success

    async def test_update_table(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        await AddSlideTool().execute({"layout_index": 6}, session)
        await AddTableTool().execute({
            "slide_number": 1,
            "left": 1.0, "top": 1.0, "width": 6.0, "height": 3.0,
            "headers": ["Name", "Value"],
            "rows": [["A", "100"]],
        }, session)
        handle = session.get_active_ppt()
        shapes = list(list(handle.prs.slides)[0].shapes)
        table_id = [s for s in shapes if s.has_table][0].shape_id
        r = await UpdateTableTool().execute({
            "shape_id": table_id,
            "updates": [{"row": 1, "col": 1, "text": "999"}],
        }, session)
        assert r.success


class TestUndoRedo:
    async def test_undo_redo(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        await AddSlideTool().execute({"layout_index": 6}, session)

        await AddTextboxTool().execute({
            "slide_number": 1,
            "left": 1.0, "top": 1.0, "width": 5.0, "height": 1.0,
            "text": "Test",
        }, session)

        session.snapshot()
        await AddShapeTool().execute({
            "slide_number": 1,
            "shape_type": "rectangle",
            "left": 0, "top": 0, "width": 1, "height": 1,
        }, session)

        count_before = len(list(list(session.get_active_ppt().prs.slides)[0].shapes))
        session.undo()
        count_after = len(list(list(session.get_active_ppt().prs.slides)[0].shapes))
        assert count_after < count_before

        session.redo()
        count_redo = len(list(list(session.get_active_ppt().prs.slides)[0].shapes))
        assert count_redo == count_before


class TestColorUtils:
    def test_parse_color(self):
        c = parse_color("#FF0000")
        assert c[0] == 255
        assert c[1] == 0
        assert c[2] == 0

    def test_parse_color_no_hash(self):
        c = parse_color("00FF00")
        assert c[1] == 255

    def test_rgb_to_hex(self):
        from pptx.dml.color import RGBColor
        assert rgb_to_hex(RGBColor(255, 0, 0)) == "#FF0000"

    def test_contrast_ratio(self):
        ratio = contrast_ratio((0, 0, 0), (255, 255, 255))
        assert ratio > 20


class TestValidator:
    async def test_validate_empty(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        issues = validate_presentation(session.get_active_ppt().prs)
        assert len(issues) == 0

    async def test_validate_out_of_bounds(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        await AddSlideTool().execute({"layout_index": 6}, session)
        await AddShapeTool().execute({
            "slide_number": 1,
            "shape_type": "rectangle",
            "left": 9.0, "top": 6.0, "width": 3.0, "height": 3.0,
        }, session)
        issues = validate_presentation(session.get_active_ppt().prs)
        warnings = [i for i in issues if i.severity == "warning"]
        assert len(warnings) > 0


class TestOutlineAndDetail:
    async def test_outline(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        await AddSlideTool().execute({"layout_index": 6}, session)
        outline = generate_outline(session.get_active_ppt().prs)
        assert "Slide 1" in outline
        assert "Slides: 1" in outline

    async def test_detail(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        await AddSlideTool().execute({"layout_index": 6}, session)
        slide = list(session.get_active_ppt().prs.slides)[0]
        detail = generate_slide_detail(slide, 0)
        assert "Slide 1 Detail" in detail
