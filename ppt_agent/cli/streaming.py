"""Streaming output formatting for the CLI."""

from __future__ import annotations

from rich.console import Console
from rich.live import Live
from rich.markdown import Markdown
from rich.spinner import Spinner
from rich.text import Text


class StreamingDisplay:
    """Manages streaming output display with rich."""

    def __init__(self, console: Console | None = None):
        self.console = console or Console()
        self._buffer = ""

    def print_chunk(self, chunk: str):
        """Print a streaming text chunk."""
        self._buffer += chunk
        # For now, just print directly. Could be enhanced with Live display.
        self.console.print(chunk, end="")

    def print_tool_call(self, tool_name: str):
        """Print a tool call indicator."""
        self.console.print(f"\n[dim]⚙ {tool_name}[/dim]", end="")

    def print_tool_result(self, summary: str, is_error: bool = False):
        """Print a tool result summary."""
        if is_error:
            self.console.print(f" [red]✗ {summary}[/red]")
        else:
            self.console.print(f" [green]✓ {summary}[/green]")

    def print_thinking(self, message: str = "Thinking..."):
        """Print a thinking indicator."""
        self.console.print(f"[dim]{message}[/dim]")

    def finish(self):
        """Finish streaming output."""
        if self._buffer:
            self.console.print()
            self._buffer = ""

    def print_markdown(self, text: str):
        """Print text as rendered markdown."""
        self.console.print(Markdown(text))
