"""Tests for data tools: read_data and batch_generate."""

from __future__ import annotations

import os
import tempfile
from pathlib import Path

from ppt_agent.core.session import SessionState
from ppt_agent.tools.presentation_tools import CreatePresentationTool, SavePresentationTool
from ppt_agent.tools.slide_tools import AddSlideTool
from ppt_agent.tools.text_tools import AddTextboxTool
from ppt_agent.tools.data_tools import ReadDataTool, BatchGenerateTool


class TestReadDataCSV:
    async def test_read_csv(self):
        with tempfile.NamedTemporaryFile(mode="w", suffix=".csv", delete=False, encoding="utf-8") as f:
            f.write("Name,Value,Category\n")
            f.write("Alpha,100,A\n")
            f.write("Beta,200,B\n")
            f.write("Gamma,300,C\n")
            path = f.name
        try:
            session = SessionState()
            r = await ReadDataTool().execute({"path": path}, session)
            assert r.success
            assert "3 rows" in r.content
            assert "Name" in r.content
        finally:
            os.unlink(path)

    async def test_read_csv_max_rows(self):
        with tempfile.NamedTemporaryFile(mode="w", suffix=".csv", delete=False, encoding="utf-8") as f:
            f.write("ID,Val\n")
            for i in range(100):
                f.write(f"{i},{i*10}\n")
            path = f.name
        try:
            session = SessionState()
            r = await ReadDataTool().execute({"path": path, "max_rows": 5}, session)
            assert r.success
        finally:
            os.unlink(path)

    async def test_read_nonexistent(self):
        session = SessionState()
        r = await ReadDataTool().execute({"path": "/nonexistent/file.csv"}, session)
        assert r.is_error

    async def test_read_unsupported_format(self):
        with tempfile.NamedTemporaryFile(suffix=".txt", delete=False) as f:
            f.write(b"hello")
            path = f.name
        try:
            session = SessionState()
            r = await ReadDataTool().execute({"path": path}, session)
            assert r.is_error
        finally:
            os.unlink(path)

    async def test_read_empty_csv(self):
        with tempfile.NamedTemporaryFile(mode="w", suffix=".csv", delete=False, encoding="utf-8") as f:
            path = f.name
        try:
            session = SessionState()
            r = await ReadDataTool().execute({"path": path}, session)
            assert r.is_error
        finally:
            os.unlink(path)


class TestBatchGenerate:
    async def test_batch_generate(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        await AddSlideTool().execute({"layout_index": 6}, session)
        await AddTextboxTool().execute({
            "slide_number": 1,
            "left": 1.0, "top": 1.0, "width": 5.0, "height": 1.0,
            "text": "Hello {Name}",
        }, session)

        with tempfile.NamedTemporaryFile(suffix=".pptx", delete=False) as f:
            template_path = f.name
        await SavePresentationTool().execute({"path": template_path}, session)

        with tempfile.NamedTemporaryFile(mode="w", suffix=".csv", delete=False, encoding="utf-8") as f:
            f.write("Name,Role\n")
            f.write("Alice,Engineer\n")
            f.write("Bob,Designer\n")
            data_path = f.name

        output_dir = tempfile.mkdtemp()

        try:
            r = await BatchGenerateTool().execute({
                "template_path": template_path,
                "data_path": data_path,
                "output_dir": output_dir,
            }, session)
            assert r.success
            assert "2/2" in r.content
            files = os.listdir(output_dir)
            assert len(files) == 2
        finally:
            os.unlink(template_path)
            os.unlink(data_path)
            import shutil
            shutil.rmtree(output_dir)

    async def test_batch_missing_template(self):
        session = SessionState()
        r = await BatchGenerateTool().execute({
            "template_path": "/nonexistent.pptx",
            "data_path": "/nonexistent.csv",
            "output_dir": "/tmp/out",
        }, session)
        assert r.is_error

    async def test_batch_with_filename_column(self):
        session = SessionState()
        await CreatePresentationTool().execute({}, session)
        await AddSlideTool().execute({"layout_index": 6}, session)
        await AddTextboxTool().execute({
            "slide_number": 1,
            "left": 1.0, "top": 1.0, "width": 5.0, "height": 1.0,
            "text": "Report for {Name}",
        }, session)

        with tempfile.NamedTemporaryFile(suffix=".pptx", delete=False) as f:
            template_path = f.name
        await SavePresentationTool().execute({"path": template_path}, session)

        with tempfile.NamedTemporaryFile(mode="w", suffix=".csv", delete=False, encoding="utf-8") as f:
            f.write("Name\n")
            f.write("Alice\n")
            data_path = f.name

        output_dir = tempfile.mkdtemp()

        try:
            r = await BatchGenerateTool().execute({
                "template_path": template_path,
                "data_path": data_path,
                "output_dir": output_dir,
                "filename_column": "Name",
            }, session)
            assert r.success
            files = os.listdir(output_dir)
            assert any("Alice" in f for f in files)
        finally:
            os.unlink(template_path)
            os.unlink(data_path)
            import shutil
            shutil.rmtree(output_dir)
