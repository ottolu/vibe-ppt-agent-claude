"""Slash command handling for the PPTAgent REPL."""

from __future__ import annotations

from pathlib import Path
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from rich.console import Console
    from ppt_agent.core.agent import PPTAgent


def is_slash_command(text: str) -> bool:
    return text.startswith("/")


async def handle_slash_command(text: str, agent: PPTAgent, console: Console) -> bool:
    """Handle a slash command. Returns False if the REPL should exit."""
    parts = text.strip().split(maxsplit=1)
    cmd = parts[0].lower()
    args = parts[1] if len(parts) > 1 else ""

    if cmd in ("/quit", "/exit", "/q"):
        console.print("[dim]Goodbye![/dim]")
        return False

    elif cmd == "/help":
        _show_help(console)

    elif cmd == "/new":
        async for chunk in agent.step("Create a new blank presentation"):
            console.print(chunk, end="")
        console.print()

    elif cmd == "/open":
        if not args:
            console.print("[red]Usage: /open <file.pptx>[/red]")
        else:
            async for chunk in agent.step(f"Open the presentation at {args}"):
                console.print(chunk, end="")
            console.print()

    elif cmd == "/save":
        path = args or None
        if agent.session.has_active_ppt():
            try:
                save_path = agent.session.save(Path(path) if path else None)
                console.print(f"[green]Saved to {save_path}[/green]")
            except Exception as e:
                console.print(f"[red]Save failed: {e}[/red]")
        else:
            console.print("[yellow]No presentation is currently open[/yellow]")

    elif cmd == "/undo":
        if agent.session.undo():
            console.print("[green]Undone[/green]")
        else:
            console.print("[yellow]Nothing to undo[/yellow]")

    elif cmd == "/redo":
        if agent.session.redo():
            console.print("[green]Redone[/green]")
        else:
            console.print("[yellow]Nothing to redo[/yellow]")

    elif cmd == "/outline":
        if agent.session.has_active_ppt():
            from ppt_agent.core.ppt_repr import generate_outline
            outline = generate_outline(agent.session.get_active_ppt().prs)
            console.print(outline)
        else:
            console.print("[yellow]No presentation is currently open[/yellow]")

    elif cmd == "/slide":
        if not args:
            console.print("[red]Usage: /slide <number>[/red]")
        else:
            try:
                slide_num = int(args)
                async for chunk in agent.step(f"Inspect slide {slide_num} and describe what's on it"):
                    console.print(chunk, end="")
                console.print()
            except ValueError:
                console.print("[red]Invalid slide number[/red]")

    elif cmd == "/preview":
        if not agent.session.has_active_ppt():
            console.print("[yellow]No presentation is currently open[/yellow]")
        else:
            from ppt_agent.preview.renderer import render_slide_to_png
            from ppt_agent.preview.terminal import display_image

            handle = agent.session.get_active_ppt()
            if args == "all":
                from ppt_agent.preview.renderer import render_all_slides
                import tempfile
                outdir = Path(tempfile.mkdtemp())
                paths = render_all_slides(handle.prs, outdir)
                if paths:
                    for p in paths:
                        display_image(p)
                else:
                    console.print("[yellow]Preview rendering failed. Is LibreOffice installed?[/yellow]")
            else:
                slide_num = int(args) if args else 1
                png = render_slide_to_png(handle.prs, slide_num - 1)
                if png:
                    display_image(png)
                else:
                    console.print("[yellow]Preview rendering failed. Is LibreOffice installed?[/yellow]")

    elif cmd == "/export":
        fmt = args.lower() if args else "pdf"
        if fmt == "pdf":
            async for chunk in agent.step("Export the current presentation to PDF"):
                console.print(chunk, end="")
            console.print()
        else:
            console.print(f"[yellow]Export format '{fmt}' not yet supported. Use 'pdf'.[/yellow]")

    elif cmd == "/review":
        if agent.session.has_active_ppt():
            from ppt_agent.preview.validator import validate_presentation, format_issues
            issues = validate_presentation(agent.session.get_active_ppt().prs)
            console.print(format_issues(issues))
        else:
            console.print("[yellow]No presentation is currently open[/yellow]")

    elif cmd == "/reset":
        agent.reset()
        console.print("[green]Conversation history cleared[/green]")

    elif cmd == "/status":
        if agent.session.has_active_ppt():
            handle = agent.session.get_active_ppt()
            console.print(f"Active: {handle.source_path or '(unsaved)'}")
            console.print(f"Slides: {handle.slide_count}")
            console.print(f"Dirty: {handle.dirty}")
            console.print(f"Undo stack: {len(agent.session._undo_stack)}")
        else:
            console.print("No presentation open")

    else:
        console.print(f"[yellow]Unknown command: {cmd}. Type /help for available commands.[/yellow]")

    return True


def _show_help(console: Console):
    help_text = """
[bold]Available Commands:[/bold]

  /new              Create a new blank presentation
  /open <file>      Open an existing .pptx file
  /save [path]      Save the current presentation
  /outline          Show presentation outline
  /slide <n>        Inspect slide n
  /preview [n|all]  Preview slide(s) in terminal
  /export [pdf]     Export to PDF
  /review           Run visual validation checks
  /undo             Undo last change
  /redo             Redo last undone change
  /status           Show current session status
  /reset            Clear conversation history
  /quit             Exit PPTAgent

[dim]Or just type your request in natural language![/dim]
"""
    console.print(help_text)
