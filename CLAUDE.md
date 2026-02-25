# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

PPTAgent is a CLI-driven PowerPoint presentation agent powered by Claude. Users interact via natural language in a terminal REPL to create, edit, and optimize .pptx files. The interaction model mirrors Claude Code but for presentations instead of code.

## Commands

```bash
# Install (requires venv — system pip is too old / PEP 668 restricted)
python3 -m venv .venv && source .venv/bin/activate
pip install -e .

# Run interactive REPL
python3 -m ppt_agent

# One-shot mode
python3 -m ppt_agent --print "Create a PPT about AI" -o output.pptx

# Specify model (default: claude-opus-4-6)
python3 -m ppt_agent --model claude-sonnet-4-20250514

# Run tests
python3 -m pytest tests/ -v

# Run a single test
python3 -m pytest tests/test_tools.py -v -k "test_name"
```

Pytest is configured with `asyncio_mode = "auto"` in pyproject.toml — async test functions work without decorators.

## Architecture

See `docs/ARCHITECTURE.md` for the visual architecture diagram.

### ReAct Loop (core/agent.py)

`PPTAgent.step()` drives the main loop: user input → Claude API streaming call → tool execution → observation → repeat until no more tool calls. Uses `client.messages.stream()` (streaming required by SDK for large max_tokens). The response is collected via `stream.get_final_message()` then parsed for text and tool_use blocks.

### System Prompt (core/prompts.py)

`build_system_prompt()` constructs the system prompt from a static base (role, tool guidelines, 16:9 layout system, color palettes, typography scale) plus a dynamic L0 outline of the currently open presentation. The layout system defines precise coordinates for headers, card grids, stats rows, and two-column layouts on 13.333" × 7.5" slides.

### Three-Layer PPT Representation (core/ppt_repr.py)

- **L0 — Outline**: Always injected into the system prompt. Shows slide count, layout names, shape type counts (~2K tokens).
- **L1 — Slide Detail**: On-demand via `inspect_slide`. Full shape info with positions, text, chart/table metadata.
- **L2 — Internal**: The live `python-pptx` Presentation object and shape index. Never serialized into context.

### Session State (core/session.py)

`SessionState` holds the active `PPTHandle` (wrapping a `python-pptx` Presentation) plus undo/redo stacks. Undo works by saving full PPTX byte snapshots before each mutation (max 20). `PPTHandle.shape_index` maps `shape_id → (slide_idx, shape)` for O(1) lookups, rebuilt after every open/undo/redo.

### Context Management (core/context.py)

`ContextManager.maybe_compress()` triggers at 70% of 180K token budget. Three-phase compression:
1. Truncate tool results in older messages (keep last 3 turns intact)
2. Remove image blocks from older messages (keep last 2 turns)
3. Trim history to first message + last 4 turns with a compression marker

### Tool System (tools/)

All tools extend `Tool` (ABC) from `tools/base.py`. Key contract:
- `name`, `description`, `input_schema` (JSON Schema for Claude API)
- `mutates_ppt: bool` — if True, `ToolRegistry` auto-snapshots before execution
- `async execute(input_data, session) -> ToolResult`
- `ToolResult` has factory methods: `ToolResult.ok(content, summary)` and `ToolResult.error(content)`
- Tools are registered in `PPTAgent._register_default_tools()`

Tool categories: presentation (create/open/save), slides, text, shapes, charts (native + matplotlib), tables, images, layout, animation, templates, preview, export, data/batch.

### Chart Dual-Track

- **Native charts** (python-pptx): Bar, Line, Pie, Scatter, Doughnut, Area — editable in PowerPoint.
- **Matplotlib charts** (chart_templates.py): Waterfall, Radar, Heatmap, Funnel — rendered as embedded images.

### Animation via lxml

python-pptx doesn't support animations. The project uses `lxml` to directly manipulate OOXML for transitions and entrance animations (`animation_tools.py`, `utils/lxml_helpers.py`).

### Preview & Validation (preview/)

- `renderer.py` — LibreOffice headless converts PPTX → PDF → PNG (via pdf2image). Requires LibreOffice installed.
- `terminal.py` — Displays rendered PNGs in iTerm2/Kitty/Sixel-capable terminals.
- `validator.py` — Rule-based checks: out-of-bounds shapes, text overflow estimates, small fonts, overlapping shapes.

### CLI (cli/)

`repl.py` — prompt_toolkit REPL with rich formatting. `commands.py` — slash command handlers. `streaming.py` — stream formatting.

## Key Design Decisions

- Default model is `claude-opus-4-6` with `max_tokens=32768`
- Streaming is mandatory — the Anthropic SDK raises `ValueError` for non-streaming calls with large max_tokens
- All tool execution is async (`async def execute`) even though the Claude API call itself is synchronous (streaming context manager)
- Shape references use `shape_id` (integer) throughout the system, not shape names
- The system prompt includes a full 16:9 layout coordinate system so Claude can place elements precisely

## Design Document

`docs/PPTAGENT_DESIGN.md` contains the comprehensive design spec (in Chinese). Consult it for detailed rationale on tool schemas, layout systems, color palettes, and the 16:9 coordinate system.
