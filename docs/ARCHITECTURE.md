# PPTAgent Architecture

## System Architecture

```
┌─────────────────────────────────────────────────────────────────────┐
│                         User Interface                              │
│                                                                     │
│   ┌──────────────────────┐       ┌────────────────────────────┐    │
│   │   Interactive REPL   │       │     One-Shot Mode          │    │
│   │   (cli/repl.py)      │       │     (--print "..." -o)     │    │
│   │   prompt_toolkit +   │       │                            │    │
│   │   rich formatting    │       │                            │    │
│   └──────────┬───────────┘       └─────────────┬──────────────┘    │
│              │                                  │                   │
│   ┌──────────┴──────────────────────────────────┴──────────────┐   │
│   │              cli/commands.py (slash commands)               │   │
│   │              cli/streaming.py (output formatting)           │   │
│   └──────────────────────────┬─────────────────────────────────┘   │
└──────────────────────────────┼─────────────────────────────────────┘
                               │
                               ▼
┌─────────────────────────────────────────────────────────────────────┐
│                      PPTAgent Core (core/)                          │
│                                                                     │
│   ┌─────────────────────────────────────────────────────────────┐  │
│   │                  ReAct Loop (agent.py)                       │  │
│   │                                                             │  │
│   │   User Input ──► System Prompt ──► Claude API (streaming)   │  │
│   │       ▲              │                    │                 │  │
│   │       │              │                    ▼                 │  │
│   │       │         ┌────┴────┐        ┌──────────┐            │  │
│   │       │         │ prompts │        │ Response │            │  │
│   │       │         │  .py    │        │ Parser   │            │  │
│   │       │         └────┬────┘        └────┬─────┘            │  │
│   │       │              │                  │                  │  │
│   │       │         L0 Outline         text + tool_use         │  │
│   │       │         injected           blocks                  │  │
│   │       │              │                  │                  │  │
│   │       │              ▼                  ▼                  │  │
│   │   Tool Results ◄── Tool Execution ◄── Tool Dispatch       │  │
│   │   (observation)    (ToolRegistry)     (by name)            │  │
│   │                                                             │  │
│   │   Loop continues until: stop_reason == "end_turn"           │  │
│   └─────────────────────────────────────────────────────────────┘  │
│                                                                     │
│   ┌──────────────────┐  ┌──────────────┐  ┌────────────────────┐  │
│   │  Context Manager  │  │ Session State │  │ PPT Representation│  │
│   │  (context.py)     │  │ (session.py)  │  │ (ppt_repr.py)     │  │
│   │                   │  │               │  │                   │  │
│   │ 180K token budget │  │ PPTHandle:    │  │ L0: Outline       │  │
│   │ 3-phase compress: │  │  ├ Presentation│  │   (system prompt) │  │
│   │  1.truncate tools │  │  ├ shape_index│  │ L1: Slide Detail  │  │
│   │  2.remove images  │  │  ├ dirty flag │  │   (on-demand)     │  │
│   │  3.trim history   │  │  └ save_path  │  │ L2: Internal      │  │
│   │                   │  │               │  │   (python-pptx)   │  │
│   │ Triggers at 70%   │  │ Undo/Redo:   │  │                   │  │
│   │                   │  │  PPTX byte    │  │                   │  │
│   │                   │  │  snapshots    │  │                   │  │
│   │                   │  │  (max 20)     │  │                   │  │
│   └──────────────────┘  └──────────────┘  └────────────────────┘  │
└─────────────────────────────────────────────────────────────────────┘
                               │
                               ▼
┌─────────────────────────────────────────────────────────────────────┐
│                       Tool Layer (tools/)                            │
│                                                                     │
│   Tool Base Class (base.py)                                         │
│   ├ name, description, input_schema                                 │
│   ├ mutates_ppt → auto-snapshot before execution                    │
│   └ async execute(input_data, session) → ToolResult                 │
│                                                                     │
│   ┌─────────────┐ ┌─────────────┐ ┌─────────────┐ ┌────────────┐  │
│   │Presentation │ │   Slides    │ │    Text     │ │   Shapes   │  │
│   │             │ │             │ │             │ │            │  │
│   │ create      │ │ add         │ │ set_text    │ │ add        │  │
│   │ open        │ │ delete      │ │ add_textbox │ │ move_resize│  │
│   │ save        │ │ inspect     │ │ find_replace│ │ delete     │  │
│   │             │ │ reorder     │ │             │ │ set_style  │  │
│   │             │ │ duplicate   │ │             │ │            │  │
│   └─────────────┘ └─────────────┘ └─────────────┘ └────────────┘  │
│                                                                     │
│   ┌─────────────┐ ┌─────────────┐ ┌─────────────┐ ┌────────────┐  │
│   │   Charts    │ │   Tables    │ │   Images    │ │   Layout   │  │
│   │             │ │             │ │             │ │            │  │
│   │ native_chart│ │ add         │ │ add         │ │ background │  │
│   │ matplotlib  │ │ update      │ │             │ │ add_line   │  │
│   │ template    │ │             │ │             │ │ notes      │  │
│   │ (dual-track)│ │             │ │             │ │            │  │
│   └─────────────┘ └─────────────┘ └─────────────┘ └────────────┘  │
│                                                                     │
│   ┌─────────────┐ ┌─────────────┐ ┌─────────────┐ ┌────────────┐  │
│   │  Animation  │ │  Templates  │ │   Preview   │ │ Data/Batch │  │
│   │  (via lxml) │ │             │ │             │ │            │  │
│   │ transition  │ │ analyze     │ │ preview_one │ │ read_data  │  │
│   │ transition  │ │ apply       │ │ preview_all │ │ batch_info │  │
│   │  _all       │ │             │ │             │ │ batch_gen  │  │
│   │ entrance    │ │             │ │             │ │            │  │
│   │  _animation │ │             │ │             │ │            │  │
│   └─────────────┘ └─────────────┘ └─────────────┘ └────────────┘  │
│                                                                     │
│   ┌─────────────┐                                                   │
│   │   Export    │                                                   │
│   │             │                                                   │
│   │ export_pdf  │                                                   │
│   └─────────────┘                                                   │
└─────────────────────────────────────────────────────────────────────┘
                               │
                               ▼
┌─────────────────────────────────────────────────────────────────────┐
│                    Preview & Validation (preview/)                   │
│                                                                     │
│   ┌──────────────────┐  ┌───────────────┐  ┌────────────────────┐  │
│   │    Renderer       │  │   Terminal    │  │    Validator       │  │
│   │  (renderer.py)    │  │ (terminal.py) │  │  (validator.py)    │  │
│   │                   │  │               │  │                    │  │
│   │ PPTX → PDF → PNG  │  │ iTerm2/Kitty │  │ Out-of-bounds      │  │
│   │ (LibreOffice      │  │ Sixel inline  │  │ Text overflow      │  │
│   │  headless +       │  │ image display │  │ Small fonts        │  │
│   │  pdf2image)       │  │               │  │ Shape overlap      │  │
│   └──────────────────┘  └───────────────┘  └────────────────────┘  │
└─────────────────────────────────────────────────────────────────────┘
                               │
                               ▼
┌─────────────────────────────────────────────────────────────────────┐
│                     Utilities (utils/)                               │
│                                                                     │
│   ┌──────────────────────┐       ┌──────────────────────────────┐  │
│   │  lxml_helpers.py     │       │  color_utils.py              │  │
│   │                      │       │                              │  │
│   │  Direct OOXML        │       │  Color parsing (#hex, rgb)   │  │
│   │  manipulation for    │       │  Contrast ratio calculation  │  │
│   │  animations &        │       │                              │  │
│   │  transitions         │       │                              │  │
│   └──────────────────────┘       └──────────────────────────────┘  │
└─────────────────────────────────────────────────────────────────────┘
                               │
                               ▼
┌─────────────────────────────────────────────────────────────────────┐
│                     External Dependencies                           │
│                                                                     │
│   anthropic SDK ──► Claude API (streaming, tool_use)                │
│   python-pptx   ──► .pptx read/write/manipulate                    │
│   lxml          ──► OOXML direct manipulation (animations)          │
│   matplotlib    ──► Chart image rendering (waterfall, radar, etc.)  │
│   Pillow        ──► Image processing                                │
│   pdf2image     ──► PDF → PNG conversion                            │
│   prompt-toolkit──► Interactive REPL                                 │
│   rich          ──► Terminal formatting & markdown rendering         │
│   LibreOffice   ──► PPTX → PDF headless conversion (optional)       │
└─────────────────────────────────────────────────────────────────────┘


## Data Flow: One-Shot PPT Generation

┌──────┐    ┌──────────┐    ┌───────────┐    ┌──────────┐    ┌──────┐
│ User │───►│ __main__ │───►│ PPTAgent  │───►│ Claude   │───►│ Tool │
│      │    │  .py     │    │ .step()   │    │ API      │    │ Exec │
└──────┘    └──────────┘    └─────┬─────┘    └──────────┘    └──┬───┘
                                  │                              │
                                  │◄─────── tool_results ────────┘
                                  │
                                  │  (loop until end_turn)
                                  │
                                  ▼
                            ┌───────────┐    ┌──────────┐
                            │ Session   │───►│ .pptx    │
                            │ .save()   │    │ file     │
                            └───────────┘    └──────────┘
```
