"""Interactive REPL for PPTAgent — prompt_toolkit + rich."""

from __future__ import annotations

import asyncio

from prompt_toolkit import PromptSession
from prompt_toolkit.history import InMemoryHistory
from prompt_toolkit.auto_suggest import AutoSuggestFromHistory
from rich.console import Console
from rich.markdown import Markdown
from rich.panel import Panel

from ppt_agent.core.agent import PPTAgent
from ppt_agent.cli.commands import handle_slash_command, is_slash_command


console = Console()


async def start_repl(model: str = "claude-sonnet-4-20250514"):
    """Start the interactive REPL session."""
    console.print(Panel.fit(
        "[bold blue]PPTAgent[/bold blue] v0.1.0 — Your PPT AI Assistant\n"
        "Type your request in natural language, or use /help for commands.\n"
        "Type /quit to exit.",
        border_style="blue",
    ))

    agent = PPTAgent(model=model)
    session = PromptSession(
        history=InMemoryHistory(),
        auto_suggest=AutoSuggestFromHistory(),
    )

    while True:
        try:
            user_input = await asyncio.to_thread(
                session.prompt,
                "\n> ",
            )
        except (EOFError, KeyboardInterrupt):
            console.print("\n[dim]Goodbye![/dim]")
            break

        user_input = user_input.strip()
        if not user_input:
            continue

        # Handle slash commands
        if is_slash_command(user_input):
            should_continue = await handle_slash_command(user_input, agent, console)
            if not should_continue:
                break
            continue

        # Send to agent
        try:
            console.print()
            async for chunk in agent.step(user_input):
                if chunk.startswith("\n[Tool:"):
                    console.print(f"[dim]{chunk.strip()}[/dim]")
                elif chunk.startswith("  Error:"):
                    console.print(f"[red]{chunk.strip()}[/red]")
                elif chunk.startswith("  "):
                    console.print(f"[dim]{chunk.strip()}[/dim]")
                else:
                    console.print(Markdown(chunk))
        except KeyboardInterrupt:
            console.print("\n[yellow]Interrupted[/yellow]")
        except Exception as e:
            console.print(f"[red]Error: {e}[/red]")
