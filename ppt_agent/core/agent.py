"""PPTAgent main class — drives the ReAct loop via Claude API tool_use."""

from __future__ import annotations

import asyncio
import logging

import anthropic
from pathlib import Path
from typing import AsyncIterator

from ppt_agent.core.session import SessionState
from ppt_agent.core.context import ContextManager
from ppt_agent.core.prompts import build_system_prompt
from ppt_agent.tools.base import ToolRegistry

logger = logging.getLogger(__name__)

# Retryable API errors
_RETRYABLE_ERRORS = (
    anthropic.RateLimitError,
    anthropic.APITimeoutError,
    anthropic.APIConnectionError,
)
_MAX_RETRIES = 3
_RETRY_BASE_DELAY = 1.0  # seconds


class PPTAgent:
    """PPTAgent — ReAct loop powered by Claude API."""

    def __init__(
        self,
        model: str = "claude-opus-4-6",
        max_tokens: int = 32768,
        max_iterations: int = 25,
    ):
        self.client = anthropic.Anthropic()
        self.model = model
        self.max_tokens = max_tokens
        self.max_iterations = max_iterations
        self.session = SessionState()
        self.tool_registry = ToolRegistry()
        self.context_manager = ContextManager()
        self.messages: list[dict] = []
        self._register_default_tools()

    def _register_default_tools(self):
        """Register all built-in tools."""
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
        from ppt_agent.tools.text_tools import (
            SetShapeTextTool,
            AddTextboxTool,
            FindReplaceTool,
        )
        from ppt_agent.tools.shape_tools import (
            AddShapeTool,
            MoveResizeShapeTool,
            DeleteShapeTool,
            SetShapeStyleTool,
        )
        from ppt_agent.tools.chart_tools import (
            AddNativeChartTool,
            AddMatplotlibChartTool,
        )
        from ppt_agent.tools.table_tools import (
            AddTableTool,
            UpdateTableTool,
        )
        from ppt_agent.tools.image_tools import AddImageTool
        from ppt_agent.tools.template_tools import AnalyzeTemplateTool, ApplyTemplateTool
        from ppt_agent.tools.export_tools import ExportPDFTool
        from ppt_agent.tools.layout_tools import (
            SetSlideBackgroundTool,
            AddLineTool,
            SetSpeakerNotesTool,
            DuplicateSlideTool,
        )
        from ppt_agent.tools.preview_tools import (
            PreviewSlideTool,
            PreviewAllTool,
        )
        from ppt_agent.tools.animation_tools import (
            SetTransitionTool,
            SetAllTransitionsTool,
            AddEntranceAnimationTool,
            AddExitAnimationTool,
            AddEmphasisAnimationTool,
        )
        from ppt_agent.tools.data_tools import (
            ReadDataTool,
            BatchGenerateInfo,
            BatchGenerateTool,
        )
        from ppt_agent.tools.chart_templates import AddTemplateChartTool
        from ppt_agent.tools.notes_tools import GenerateSpeakerNotesTool

        tools = [
            CreatePresentationTool(),
            OpenPresentationTool(),
            SavePresentationTool(),
            AddSlideTool(),
            DeleteSlideTool(),
            InspectSlideTool(),
            ReorderSlidesTool(),
            SetShapeTextTool(),
            AddTextboxTool(),
            FindReplaceTool(),
            AddShapeTool(),
            MoveResizeShapeTool(),
            DeleteShapeTool(),
            SetShapeStyleTool(),
            AddNativeChartTool(),
            AddMatplotlibChartTool(),
            AddTemplateChartTool(),
            AddTableTool(),
            UpdateTableTool(),
            AddImageTool(),
            AnalyzeTemplateTool(),
            ApplyTemplateTool(),
            ExportPDFTool(),
            SetSlideBackgroundTool(),
            AddLineTool(),
            SetSpeakerNotesTool(),
            DuplicateSlideTool(),
            PreviewSlideTool(),
            PreviewAllTool(),
            SetTransitionTool(),
            SetAllTransitionsTool(),
            AddEntranceAnimationTool(),
            AddExitAnimationTool(),
            AddEmphasisAnimationTool(),
            ReadDataTool(),
            BatchGenerateInfo(),
            BatchGenerateTool(),
            GenerateSpeakerNotesTool(),
        ]
        for tool in tools:
            self.tool_registry.register(tool)

    async def _call_api_with_retry(self, system: str) -> object:
        """Call Claude API with exponential backoff retry for transient errors."""
        for attempt in range(_MAX_RETRIES):
            try:
                with self.client.messages.stream(
                    model=self.model,
                    max_tokens=self.max_tokens,
                    system=system,
                    messages=self.messages,
                    tools=self.tool_registry.get_tool_schemas(),
                ) as stream:
                    return stream.get_final_message()
            except _RETRYABLE_ERRORS as e:
                if attempt == _MAX_RETRIES - 1:
                    raise
                delay = _RETRY_BASE_DELAY * (2 ** attempt)
                logger.warning("API call failed (attempt %d/%d): %s. Retrying in %.1fs", attempt + 1, _MAX_RETRIES, e, delay)
                await asyncio.sleep(delay)
        # unreachable, but satisfies type checker
        raise RuntimeError("Exhausted retries")

    async def step(self, user_input: str) -> AsyncIterator[str]:
        """Process one user input through the full ReAct loop. Yields text chunks."""
        system = build_system_prompt(self.session)
        self.messages.append({"role": "user", "content": user_input})

        iteration = 0
        while True:
            iteration += 1
            if iteration > self.max_iterations:
                yield "\n[Reached maximum iteration limit. Stopping to avoid infinite loop.]\n"
                break

            self.context_manager.maybe_compress(self.messages)

            try:
                response = await self._call_api_with_retry(system)
            except _RETRYABLE_ERRORS as e:
                yield f"\n[API error after {_MAX_RETRIES} retries: {e}]\n"
                break
            except anthropic.APIError as e:
                yield f"\n[API error: {e}]\n"
                break

            # Build assistant message content
            assistant_content = []
            text_parts = []

            for block in response.content:
                if block.type == "text":
                    assistant_content.append({"type": "text", "text": block.text})
                    text_parts.append(block.text)
                elif block.type == "tool_use":
                    assistant_content.append({
                        "type": "tool_use",
                        "id": block.id,
                        "name": block.name,
                        "input": block.input,
                    })

            self.messages.append({"role": "assistant", "content": assistant_content})

            # Yield text to the user
            for text in text_parts:
                yield text

            # Check for tool calls
            tool_uses = [b for b in response.content if b.type == "tool_use"]
            if not tool_uses:
                break

            # Execute tools and collect results
            tool_results = []
            for tool_use in tool_uses:
                yield f"\n[Tool: {tool_use.name}]\n"
                result = await self.tool_registry.execute(
                    tool_use.name,
                    tool_use.input,
                    self.session,
                )
                content = result.content if isinstance(result.content, str) else str(result.content)
                if result.is_error:
                    yield f"  Error: {content}\n"
                else:
                    # Show a brief summary
                    summary = result.summary or (content[:200] + "..." if len(content) > 200 else content)
                    yield f"  {summary}\n"

                tool_results.append({
                    "type": "tool_result",
                    "tool_use_id": tool_use.id,
                    "content": content,
                    "is_error": result.is_error,
                })

            self.messages.append({"role": "user", "content": tool_results})

            # If stop_reason is end_turn (not tool_use), break
            if response.stop_reason == "end_turn":
                break

    async def run_oneshot(self, instruction: str, output_path: str | None = None):
        """Run a single instruction (non-interactive mode)."""
        async for chunk in self.step(instruction):
            print(chunk, end="", flush=True)
        print()

        if output_path and self.session.has_active_ppt():
            self.session.save(Path(output_path))
            print(f"Saved to {output_path}")

    def reset(self):
        """Reset conversation history."""
        self.messages.clear()
