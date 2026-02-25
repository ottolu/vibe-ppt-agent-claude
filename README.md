# PPTAgent

A CLI-driven PowerPoint presentation agent powered by Claude. Create, edit, and optimize `.pptx` files through natural language conversation in your terminal.

Think of it as **Claude Code, but for presentations**.

## Features

- **Natural Language PPT Creation** — Describe what you want, the agent builds it
- **Interactive REPL** — Conversational editing with undo/redo support
- **35 Tools** — Full control over slides, text, shapes, charts, tables, images, animations, and more
- **Dual-Track Charts** — Native PowerPoint charts (editable) + Matplotlib charts (waterfall, radar, heatmap, funnel)
- **Template System** — Analyze and apply existing `.pptx` templates with brand consistency
- **Animations & Transitions** — OOXML-level animation support via lxml
- **Data-Driven Batch Generation** — Generate personalized presentations from CSV/Excel data
- **Terminal Preview** — Render slides as images directly in iTerm2/Kitty/Sixel terminals
- **Visual Validation** — Automatic checks for out-of-bounds shapes, text overflow, small fonts, overlapping elements
- **Context Management** — Smart compression to handle long editing sessions within token limits

## Quick Start

```bash
# Clone and install
git clone git@github.com:luotto/ppt-agent.git
cd ppt-agent
python3 -m venv .venv && source .venv/bin/activate
pip install -e .

# Set your Anthropic API key
export ANTHROPIC_API_KEY="sk-ant-..."

# Launch interactive REPL
python3 -m ppt_agent
```

## Usage

### Interactive Mode

```bash
python3 -m ppt_agent
```

Then chat naturally:

```
> 帮我做一个关于AI发展趋势的PPT，10页，专业商务风格
> 把第3页的标题改成"市场分析"
> 给所有页面加上淡入过渡效果
> /save output.pptx
```

### One-Shot Mode

```bash
python3 -m ppt_agent --print "Create a 5-slide pitch deck about our startup" -o pitch.pptx
```

### Specify Model

```bash
# Default: claude-opus-4-6
python3 -m ppt_agent --model claude-sonnet-4-20250514
```

## Architecture

```
User (natural language)
    │
    ▼
┌─────────────────────────────────┐
│   CLI Layer (prompt_toolkit)    │
│   REPL / One-Shot / Streaming   │
└───────────────┬─────────────────┘
                │
                ▼
┌─────────────────────────────────┐
│   PPTAgent Core (ReAct Loop)    │
│   Claude API ←→ Tool Execution  │
│                                 │
│   Context Manager (180K budget) │
│   Session State (undo/redo)     │
│   3-Layer PPT Representation    │
└───────────────┬─────────────────┘
                │
                ▼
┌─────────────────────────────────┐
│   Tool Layer (35 tools)         │
│   Presentation │ Slides │ Text  │
│   Shapes │ Charts │ Tables      │
│   Images │ Layout │ Animation   │
│   Templates │ Preview │ Export  │
│   Data/Batch                    │
└───────────────┬─────────────────┘
                │
                ▼
┌─────────────────────────────────┐
│   python-pptx + lxml + matplotlib│
│   LibreOffice (preview/export)  │
└─────────────────────────────────┘
```

See [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md) for the full architecture diagram.

## Tool Categories

| Category | Tools | Description |
|----------|-------|-------------|
| Presentation (3) | create, open, save | File lifecycle management |
| Slides (5) | add, delete, inspect, reorder, duplicate | Slide-level operations |
| Text (3) | set_text, add_textbox, find_replace | Text content manipulation |
| Shapes (4) | add, move_resize, delete, set_style | Shape management and styling |
| Charts (3) | native_chart, matplotlib_chart, template_chart | Dual-track chart system |
| Tables (2) | add, update | Table creation and editing |
| Images (1) | add | Image insertion |
| Layout (3) | background, add_line, speaker_notes | Slide layout and decoration |
| Animation (3) | transition, all_transitions, entrance_animation | Motion effects via lxml |
| Templates (2) | analyze, apply | Template analysis and application |
| Preview (2) | preview_slide, preview_all | Visual rendering |
| Data/Batch (3) | read_data, batch_info, batch_generate | Data-driven generation |
| Export (1) | export_pdf | PDF export via LibreOffice |

## Requirements

- Python >= 3.9
- [Anthropic API key](https://console.anthropic.com/)
- LibreOffice (optional, for preview rendering and PDF export)

## Development

```bash
# Run all tests
python3 -m pytest tests/ -v

# Run a specific test file
python3 -m pytest tests/test_tools.py -v

# Run a specific test
python3 -m pytest tests/test_tools.py -v -k "test_name"
```

## Design

See [docs/PPTAGENT_DESIGN.md](docs/PPTAGENT_DESIGN.md) for the comprehensive design document (in Chinese), covering tool schemas, the 16:9 layout coordinate system, color palettes, and architectural decisions.

## License

MIT
