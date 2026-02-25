"""Tool base class, ToolResult, and ToolRegistry."""

from __future__ import annotations

from abc import ABC, abstractmethod
from dataclasses import dataclass, field
from typing import Any, TYPE_CHECKING

if TYPE_CHECKING:
    from ppt_agent.core.session import SessionState


@dataclass
class ToolResult:
    """Result returned by a tool execution."""
    success: bool
    content: str
    summary: str = ""
    is_error: bool = False

    @classmethod
    def ok(cls, content: str, summary: str = "") -> ToolResult:
        return cls(success=True, content=content, summary=summary)

    @classmethod
    def error(cls, content: str) -> ToolResult:
        return cls(success=False, content=content, summary=content, is_error=True)


class Tool(ABC):
    """Abstract base class for all PPTAgent tools."""
    name: str
    description: str
    input_schema: dict
    mutates_ppt: bool = False  # If True, session.snapshot() is called before execution

    @abstractmethod
    async def execute(self, input_data: dict, session: SessionState) -> ToolResult:
        ...


class ToolRegistry:
    """Registry of available tools."""

    def __init__(self):
        self._tools: dict[str, Tool] = {}

    def register(self, tool: Tool):
        self._tools[tool.name] = tool

    def get(self, name: str) -> Tool | None:
        return self._tools.get(name)

    def get_tool_schemas(self) -> list[dict]:
        """Return tool schemas in Claude API format."""
        return [
            {
                "name": t.name,
                "description": t.description,
                "input_schema": t.input_schema,
            }
            for t in self._tools.values()
        ]

    async def execute(self, name: str, input_data: dict, session: SessionState) -> ToolResult:
        tool = self._tools.get(name)
        if not tool:
            return ToolResult.error(f"Unknown tool: {name}")
        if tool.mutates_ppt and session.has_active_ppt():
            session.snapshot()
        try:
            return await tool.execute(input_data, session)
        except Exception as e:
            return ToolResult.error(f"Tool '{name}' failed: {e}")
