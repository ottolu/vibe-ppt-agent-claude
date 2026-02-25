# PPTAgent — 类 Claude Code / Codex 的 PPT 智能体设计方案

## 一、产品定位与核心理念

PPTAgent 是一个**终端/CLI 驱动的 PPT 智能体**，用户通过自然语言对话来创建、编辑、优化演示文稿。它的交互范式类似 Claude Code 对代码的操作方式——用户描述意图，Agent 自主规划、执行、迭代，最终输出高质量的 .pptx 文件。

**核心理念：** 把"做 PPT"这件事从"手动拖拽排版"变成"描述意图 → Agent 自主完成"。

---

## 二、整体架构

```
用户 (自然语言)
    │
    ▼
┌─────────────────────────────────────────┐
│           PPTAgent 主循环               │
│  (ReAct Loop: 推理 → 行动 → 观察)       │
│                                         │
│  ┌─────────┐  ┌──────────┐  ┌────────┐ │
│  │ Planner │→│ Executor │→│ Review │ │
│  │ (规划)   │  │ (执行)    │  │ (审查) │ │
│  └─────────┘  └──────────┘  └────────┘ │
│         ↕            ↕           ↕      │
│  ┌──────────────────────────────────┐   │
│  │         Tool Layer (工具层)       │   │
│  │  文件读写 | 模板引擎 | 图表生成   │   │
│  │  图片搜索 | 数据分析 | 网络检索   │   │
│  └──────────────────────────────────┘   │
└─────────────────────────────────────────┘
    │
    ▼
输出: .pptx / .pdf / 预览图
```

---

## 三、完整功能清单与示例

### 3.1 从零创建演示文稿

**功能描述：** 用户给出主题/大纲/一段文字，Agent 自动生成完整的 PPT。

**示例交互：**
```
用户: 帮我做一个关于"2025年中国新能源汽车市场分析"的PPT，大概15页，
      面向投资人，风格要专业商务。

Agent: 我来为你规划这份演示文稿。

📋 大纲规划：
  1. 封面页
  2. 目录
  3. 市场概览 — 全球 vs 中国市场规模
  4. 政策环境 — 补贴退坡、碳积分政策
  5. 竞争格局 — 比亚迪/特斯拉/蔚小理市占率
  6. 技术趋势 — 固态电池、800V架构、智驾
  7. 消费者画像 — 购买动机与偏好
  8. 产业链分析 — 上游锂矿到下游充电桩
  9. 财务数据对比 — 主要车企营收/利润
  10. 风险因素
  11. 投资机会
  12. 未来展望 (2025-2030)
  13-14. 附录 — 数据来源、详细图表
  15. 致谢/联系方式

🎨 设计方案：深蓝+白色主色调，无衬线字体，数据驱动型布局
📊 将自动生成 6 个图表（柱状图、饼图、折线图、瀑布图）

是否需要调整大纲或风格？
```

---

### 3.2 基于模板创建

**功能描述：** 用户提供一个 .pptx 模板文件，Agent 识别模板的母版布局、配色、字体，并基于模板风格生成内容。

**示例交互：**
```
用户: 用 ./templates/company-brand.pptx 这个模板，帮我做一个Q3季度汇报。

Agent: 我已分析你的模板：
  - 母版布局：6种（封面、目录、标题+正文、双栏、图表页、结尾页）
  - 配色方案：#1A73E8 (主色), #34A853 (辅色), #333333 (文字)
  - 字体：标题用"思源黑体 Bold"，正文用"思源黑体 Regular"
  - Logo 位置：右上角固定

我将严格遵循这些品牌规范来生成内容。请告诉我Q3汇报需要涵盖哪些内容？
```

---

### 3.3 内容编辑与修改

**功能描述：** 对已有 PPT 进行精确的内容修改——修改文字、替换图片、调整顺序等。

**示例交互：**
```
用户: 打开 ./quarterly-report.pptx，把第5页的柱状图数据更新一下，
      Q3营收改成 3.2亿，Q4预测改成 3.8亿。

Agent: ✅ 已更新第5页柱状图：
  - Q3 营收: 2.8亿 → 3.2亿
  - Q4 预测: 3.5亿 → 3.8亿
  - 图表标题已同步更新为"2025年度营收趋势（更新版）"
  - Y轴刻度已自动调整

已保存到 ./quarterly-report-v2.pptx
```

---

### 3.4 布局与排版

**功能描述：** 智能排版——自动对齐、间距调整、元素分布、响应式布局。

### 3.5 图表生成与数据可视化

**功能描述：** 根据数据自动选择最佳图表类型，生成嵌入式图表。

**支持的图表类型：**
- 柱状图 / 条形图（对比）
- 折线图（趋势）
- 饼图 / 环形图（占比）
- 散点图（相关性）
- 瀑布图（增减分析）
- 雷达图（多维对比）
- 甘特图（时间线）
- 桑基图（流向）
- 树状图（层级）

### 3.6 图片与多媒体

**功能描述：** 搜索/生成/插入图片，处理图片裁剪、滤镜、蒙版等。

### 3.7 动画与过渡效果

**功能描述：** 为幻灯片添加进入/退出动画、页面切换效果。

### 3.8 演讲者备注 (Speaker Notes)

**功能描述：** 为每页自动生成演讲者备注，包含讲解要点、过渡语、预计时长。

### 3.9 风格与主题切换

**功能描述：** 一键切换整个 PPT 的视觉风格。

### 3.10 内容智能优化

**功能描述：** 分析现有 PPT 的内容质量，给出优化建议并执行。

### 3.11 多格式导出

**功能描述：** 将 PPT 导出为多种格式。

| 格式 | 用途 |
|------|------|
| .pptx | 标准 PowerPoint 文件 |
| .pdf | 打印/分享 |
| .pdf (含备注) | 讲义模式，每页下方附备注 |
| .png / .jpg | 单页图片导出 |
| .html | 网页版演示 (reveal.js) |
| .mp4 | 视频版（自动播放+配音） |
| .key | Keynote 格式 |

### 3.12 数据驱动批量生成

**功能描述：** 基于数据源（CSV/Excel/数据库）批量生成个性化 PPT。

### 3.13 协作与版本管理

**功能描述：** 跟踪修改历史，支持多版本对比和回滚。

### 3.14 PPT 解读与分析

**功能描述：** 读取一份已有的 PPT，理解其内容并回答问题。

### 3.15 实时预览

**功能描述：** 每次修改后自动生成预览图，用户无需打开 PowerPoint 即可查看效果。

---

## 四、交互模式

### 4.1 交互式模式 (Interactive REPL)
```bash
$ pptagent

PPTAgent v1.0 — 你的 PPT 智能助手
输入 /help 查看所有命令

> 帮我做一个产品发布会的PPT
```

### 4.2 单次命令模式 (One-shot)
```bash
$ pptagent --print "基于 data.csv 生成一份销售周报PPT" -o weekly-report.pptx
```

### 4.3 管道模式 (Pipeline)
```bash
$ cat brief.md | pptagent --print "根据这份简报生成PPT" -o output.pptx
```

### 4.4 监听模式 (Watch)
```bash
$ pptagent watch ./data/ --template report.pptx --output ./reports/
# 当 data 目录下的文件变化时，自动重新生成 PPT
```

---

## 五、Slash 命令

| 命令 | 功能 |
|------|------|
| `/new` | 创建新演示文稿 |
| `/open <file>` | 打开已有 PPT |
| `/save` | 保存当前文件 |
| `/export <format>` | 导出为指定格式 |
| `/preview` | 生成当前页预览 |
| `/preview all` | 生成全部页面预览 |
| `/outline` | 显示/编辑大纲 |
| `/theme <name>` | 切换主题风格 |
| `/review` | 审查当前 PPT |
| `/history` | 查看修改历史 |
| `/undo` | 撤销上一步操作 |
| `/template list` | 列出可用模板 |
| `/slide <n>` | 跳转到第 n 页 |
| `/batch` | 进入批量生成模式 |
| `/notes` | 生成/编辑演讲者备注 |
| `/present` | 进入演示模式（终端预览） |

---

## 六、工具层 (Tool Layer)

类似 Claude Code 的工具系统，PPTAgent 的 LLM 可以调用以下工具：

| 工具 | 功能 |
|------|------|
| `ReadPPTX` | 读取 .pptx 文件结构和内容 |
| `WritePPTX` | 创建/修改 .pptx 文件 |
| `ReadSlide` | 读取单页幻灯片的详细信息 |
| `EditSlide` | 编辑单页内容（文字、位置、大小） |
| `AddSlide` | 添加新幻灯片 |
| `DeleteSlide` | 删除幻灯片 |
| `ReorderSlides` | 调整幻灯片顺序 |
| `AddChart` | 插入图表 |
| `AddTable` | 插入表格 |
| `AddImage` | 插入图片 |
| `AddShape` | 插入形状 |
| `SetAnimation` | 设置动画效果 |
| `SetTransition` | 设置页面切换效果 |
| `ApplyTheme` | 应用主题/模板 |
| `ExportFile` | 导出为各种格式 |
| `RenderPreview` | 渲染预览图 |
| `SearchImage` | 搜索网络图片 |
| `GenerateImage` | AI 生成图片 |
| `ReadCSV` | 读取数据文件 |
| `WebSearch` | 搜索网络信息 |
| `AnalyzeData` | 分析数据并推荐可视化方案 |

---

## 七、技术栈建议

| 层级 | 技术选型 |
|------|---------|
| LLM | Claude API (Sonnet/Opus) |
| Agent 框架 | 自研 ReAct Loop / Claude Agent SDK |
| PPT 引擎 | python-pptx (核心) |
| 图表渲染 | matplotlib / plotly → 嵌入为图片或原生图表 |
| 图片生成 | DALL-E / Stable Diffusion API |
| 图片搜索 | Unsplash API / Pexels API |
| 预览渲染 | LibreOffice headless (pptx → png) |
| PDF 导出 | LibreOffice headless (pptx → pdf) |
| 数据处理 | pandas |
| CLI 框架 | Click / Typer (Python) |
| 模板系统 | Jinja2 风格的占位符替换 |

---

## 八、与现有产品的差异化

| 维度 | Gamma/Tome/美图PPT | Microsoft Copilot | **PPTAgent** |
|------|-------------------|-------------------|-------------|
| 交互方式 | Web GUI | Office 内嵌 | **CLI/终端** |
| 输出格式 | 私有格式/Web | .pptx | **.pptx (标准)** |
| 可编程性 | 低 | 低 | **高 (管道/脚本)** |
| 模板自由度 | 平台模板 | Office 模板 | **任意 .pptx 模板** |
| 批量生成 | 不支持 | 不支持 | **原生支持** |
| 数据驱动 | 有限 | 有限 | **深度集成** |
| 本地运行 | 否 | 否 | **是** |
| 开源 | 否 | 否 | **可开源** |
| 价格 | 订阅制 | M365订阅 | **按 API 用量** |

---

## 九、典型使用场景

1. **咨询顾问**：快速生成客户方案书，批量定制化
2. **数据分析师**：数据报告自动化，CSV → PPT 一键转换
3. **产品经理**：产品发布会 deck、竞品分析报告
4. **销售团队**：客户提案批量生成，个性化定制
5. **教育工作者**：课件批量制作
6. **创业者**：融资 BP 快速迭代
7. **开发者/DevOps**：CI/CD 中自动生成项目汇报

---

## 十、技术实现方案

### 10.1 Agent 核心架构 — ReAct Loop

PPTAgent 的核心是一个基于 Claude API `tool_use` 的 ReAct 循环，不依赖 LangChain 等框架，直接调用 API：

```python
# ppt_agent/core/agent.py

import anthropic
from typing import AsyncIterator

class PPTAgent:
    """PPTAgent 主类 — 驱动 ReAct Loop"""

    def __init__(self, model: str = "claude-sonnet-4-20250514"):
        self.client = anthropic.Anthropic()
        self.model = model
        self.session = SessionState()          # 会话状态（当前打开的 PPT、undo 栈等）
        self.tool_registry = ToolRegistry()    # 工具注册表
        self.context_manager = ContextManager() # context 压缩策略
        self.messages: list[dict] = []         # 对话历史

    async def run(self, user_input: str) -> AsyncIterator[str]:
        """处理一次用户输入，驱动完整的 ReAct 循环"""

        # 1. 构建 system prompt（含当前 PPT 的 outline 摘要）
        system = self._build_system_prompt()

        # 2. 添加用户消息
        self.messages.append({"role": "user", "content": user_input})

        # 3. ReAct 循环：推理 → 工具调用 → 观察 → 继续
        while True:
            # 压缩历史（如果接近 context 上限）
            self.context_manager.maybe_compress(self.messages)

            # 调用 Claude API（流式）
            response = self.client.messages.create(
                model=self.model,
                max_tokens=8192,
                system=system,
                messages=self.messages,
                tools=self.tool_registry.get_tool_schemas(),
                stream=True,
            )

            # 收集完整响应
            assistant_msg = self._collect_stream(response)
            self.messages.append({"role": "assistant", "content": assistant_msg["content"]})

            # 检查是否有 tool_use blocks
            tool_uses = [b for b in assistant_msg["content"] if b["type"] == "tool_use"]

            if not tool_uses:
                # 没有工具调用 → 循环结束，返回文本响应
                break

            # 执行所有工具调用，收集结果
            tool_results = []
            for tool_use in tool_uses:
                result = await self.tool_registry.execute(
                    tool_use["name"],
                    tool_use["input"],
                    self.session,
                )
                tool_results.append({
                    "type": "tool_result",
                    "tool_use_id": tool_use["id"],
                    "content": result.content,
                    "is_error": result.is_error,
                })

            # 将 tool_result 添加到消息历史
            self.messages.append({"role": "user", "content": tool_results})

    def _build_system_prompt(self) -> str:
        """动态构建 system prompt，嵌入当前 PPT 的 outline"""
        base = SYSTEM_PROMPT_BASE

        if self.session.has_active_ppt():
            handle = self.session.get_active_ppt()
            outline = generate_outline(handle.prs)
            base += f"\n\n## Currently Open Presentation\n```\n{outline}\n```"

        return base
```

### 10.2 PPT 的三层表示法 (Context Representation)

**核心挑战**：一个 50 页的 PPT 可能有数百个 shape，完整描述会占满 context window。

**解决方案**：三层渐进式表示，按需加载。

```
┌──────────────────────────────────────────────────────────────────┐
│  Context Window Budget (~200K tokens)                            │
│                                                                  │
│  ┌─────────────────────────────────────────────────────┐        │
│  │ System Prompt (常驻, ~3K tokens)                     │ ◄─ L0 │
│  │ ├── 角色定义 + 工具使用规范                            │        │
│  │ └── 当前 PPT 的 Outline (~50 slides ≈ 2K tokens)     │        │
│  └─────────────────────────────────────────────────────┘        │
│                                                                  │
│  ┌─────────────────────────────────────────────────────┐        │
│  │ Tool Results (按需, 每次 ~1-2K tokens)                │ ◄─ L1 │
│  │ ├── inspect_slide 返回单页详情                        │        │
│  │ ├── 旧的 tool results → 自动压缩为摘要                │        │
│  │ └── 其他工具结果                                      │        │
│  └─────────────────────────────────────────────────────┘        │
│                                                                  │
│  ┌─────────────────────────────────────────────────────┐        │
│  │ Tool Internal (不进入 context)                       │ ◄─ L2 │
│  │ ├── python-pptx Presentation 对象 (内存中)            │        │
│  │ ├── shape_id → shape 对象索引                        │        │
│  │ └── 完整 XML 数据                                    │        │
│  └─────────────────────────────────────────────────────┘        │
└──────────────────────────────────────────────────────────────────┘
```

**L0 — Outline（始终在 system prompt 中）：**
```
Presentation: 13.33" × 7.50"
Slides: 12
---
Slide 1 [Title Slide]: Q4 2025 Business Review
  Shapes: 2 placeholder
Slide 2 [Title and Content]: Executive Summary
  Shapes: 2 placeholder, 1 textbox
...
```

**L1 — inspect_slide 返回的单页详情：**
```
## Slide 3 Detail
Layout: Blank
Notes: (none)

### Shapes (4 total):
  [15] textbox name="Title" pos=(0.50", 0.30", 12.00"×0.80")
      text: "Revenue Breakdown by Product Line"
  [16] chart name="Chart 1" pos=(0.80", 1.50", 7.50"×5.00")
      chart_type: COLUMN_CLUSTERED
      data: Categories=[Q1,Q2,Q3,Q4], Series=[ProductA(120,135,142,158)]
  ...
```

### 10.3 会话状态与 Undo 机制

```python
# ppt_agent/core/session.py

from dataclasses import dataclass, field
from pathlib import Path
import io

@dataclass
class PPTHandle:
    """封装一个打开的 PPT 文件"""
    prs: "Presentation"
    source_path: Path | None
    save_path: Path | None
    dirty: bool = False
    shape_index: dict = field(default_factory=dict)

    def rebuild_index(self):
        """重建 shape_id 索引"""
        self.shape_index.clear()
        for slide_idx, slide in enumerate(self.prs.slides):
            for shape in slide.shapes:
                self.shape_index[shape.shape_id] = (slide_idx, shape)


class SessionState:
    """管理整个会话的状态"""

    def __init__(self):
        self.active_ppt: PPTHandle | None = None
        self._undo_stack: list[bytes] = []
        self._redo_stack: list[bytes] = []
        self.max_undo = 20

    def snapshot(self):
        """在每次修改前保存快照（用于 undo）"""
        buf = io.BytesIO()
        self.active_ppt.prs.save(buf)
        self._undo_stack.append(buf.getvalue())
        self._redo_stack.clear()
        if len(self._undo_stack) > self.max_undo:
            self._undo_stack.pop(0)

    def undo(self) -> bool:
        if not self._undo_stack:
            return False
        buf = io.BytesIO()
        self.active_ppt.prs.save(buf)
        self._redo_stack.append(buf.getvalue())
        prev = self._undo_stack.pop()
        self.active_ppt.prs = Presentation(io.BytesIO(prev))
        self.active_ppt.rebuild_index()
        return True
```

### 10.4 工具系统设计 (Tool Layer)

```python
# ppt_agent/tools/base.py

from abc import ABC, abstractmethod
from dataclasses import dataclass
from typing import Any

@dataclass
class ToolResult:
    success: bool
    content: str | list[dict]
    summary: str = ""
    is_error: bool = False

class Tool(ABC):
    name: str
    description: str
    input_schema: dict

    @abstractmethod
    async def execute(self, input_data: dict, session: SessionState) -> ToolResult:
        ...

class ToolRegistry:
    def __init__(self):
        self._tools: dict[str, Tool] = {}

    def register(self, tool: Tool):
        self._tools[tool.name] = tool

    def get_tool_schemas(self) -> list[dict]:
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
            return ToolResult(success=False, content=f"Unknown tool: {name}", is_error=True)
        if getattr(tool, 'mutates_ppt', False) and session.active_ppt:
            session.snapshot()
        return await tool.execute(input_data, session)
```

### 10.5 图表方案 — 双轨策略

| 方案 | 适用场景 | 优点 | 缺点 |
|------|---------|------|------|
| **python-pptx 原生图表** | 柱状图、折线图、饼图、散点图 | 可在 PowerPoint 中编辑数据 | 样式控制有限 |
| **matplotlib 渲染为图片** | 瀑布图、雷达图、桑基图、热力图 | 支持任意图表类型 | 不可编辑 |

### 10.6 模板系统 — 品牌模板分析

提取配色方案、可用布局、字体信息，严格遵循品牌规范生成内容。

### 10.7 预览与导出

LibreOffice headless 模式渲染 PPTX → PNG/PDF。支持 iTerm2/Kitty/Sixel 终端图片显示。

### 10.8 Vision 增强 — 让 LLM "看到" 渲染效果

渲染 slide 为图片后，作为 image content block 放入 tool_result，让 Claude Vision 评估视觉效果。

**VisualValidator — 规则化视觉检查：**

| 检查项 | 规则 |
|--------|------|
| 元素超出边界 | shape.left + shape.width > slide_width |
| 文字溢出 | 字符数 > 估算面积容量 × 1.2 |
| 元素重叠 | 两个 shape 的矩形相交 |
| 字号过小 | font_size < 14pt（投影场景） |
| 对比度不足 | 文字颜色与背景颜色的对比度 < 4.5:1 |

### 10.9 Context 压缩策略

渐进式降级：tool_result 截断 → 图片移除 → 历史裁剪。

### 10.10 python-pptx 能力边界

| 能力 | 支持度 | 说明 |
|------|--------|------|
| 添加 Slide | ✅ 完整 | 基于 layout |
| 删除 Slide | ⚠️ 需 lxml | 无官方 API |
| 复制/重排 Slide | ⚠️ 需 lxml | 深拷贝 XML 节点 |
| AutoShape/TextBox/Picture | ✅ 完整 | |
| Table | ✅ 完整 | |
| 原生 Chart | ✅ 大部分 | Bar/Line/Pie/Scatter/Doughnut/Area |
| Group shapes | ⚠️ 读取可以，创建需 lxml | |
| SmartArt | ❌ | 只能看到容器 |
| 动画 Animations | ❌ | python-pptx 不支持，需 lxml |
| 页面切换 Transitions | ❌ | python-pptx 不支持，需 lxml |
| 音频/视频 | ❌ | |
| 渐变/阴影/3D | ⚠️ 需 lxml 直接操作 XML | |

### 10.11 CLI 框架

基于 prompt_toolkit + rich 的交互式 REPL，支持流式输出和 slash 命令。

---

## 十一、项目结构

```
pptagent/
├── pyproject.toml
├── ppt_agent/
│   ├── __init__.py
│   ├── __main__.py              # CLI 入口
│   ├── cli/
│   │   ├── repl.py              # 交互式 REPL
│   │   ├── commands.py          # /help, /status 等 slash commands
│   │   └── streaming.py         # 流式输出格式化
│   ├── core/
│   │   ├── agent.py             # PPTAgent 主类 + ReAct Loop
│   │   ├── context.py           # Context 管理 + 压缩
│   │   ├── session.py           # 会话状态 + undo
│   │   ├── prompts.py           # System prompt 构建
│   │   └── ppt_repr.py          # PPT 三层表示（outline/detail/internal）
│   ├── tools/
│   │   ├── base.py              # Tool 基类 + Registry
│   │   ├── presentation_tools.py # create/open/save
│   │   ├── slide_tools.py       # add/delete/reorder/inspect
│   │   ├── shape_tools.py       # add/move/delete/style shapes
│   │   ├── text_tools.py        # set_text/add_textbox/find_replace
│   │   ├── chart_tools.py       # 原生图表 + matplotlib
│   │   ├── table_tools.py       # add/update tables
│   │   ├── image_tools.py       # add/replace images
│   │   ├── template_tools.py    # analyze/apply templates
│   │   └── export_tools.py      # preview/PDF/images
│   ├── preview/
│   │   ├── renderer.py          # LibreOffice headless
│   │   ├── terminal.py          # iTerm2/Kitty/Sixel 图片显示
│   │   └── validator.py         # 规则化视觉检查
│   └── utils/
│       ├── lxml_helpers.py      # python-pptx 的 lxml 补丁（删除slide/动画等）
│       └── color_utils.py       # 颜色转换
├── tests/
│   ├── test_agent.py
│   ├── test_tools/
│   └── fixtures/                # 测试用 .pptx 文件
└── examples/
    └── create_pitch_deck.md     # 示例会话
```

### 依赖清单

```toml
[project]
name = "pptagent"
version = "0.1.0"
requires-python = ">=3.11"
dependencies = [
    "anthropic>=0.40.0",
    "python-pptx>=1.0.0",
    "lxml>=5.0",
    "prompt-toolkit>=3.0",
    "rich>=13.0",
    "matplotlib>=3.8",
    "pdf2image>=1.16",
    "Pillow>=10.0",
]
```

---

## 十二、关键设计决策总结

| # | 决策 | 选择 | 理由 |
|---|------|------|------|
| 1 | Agent 循环 | 原生 Claude tool_use | 不依赖第三方框架 |
| 2 | PPT 表示 | 三层渐进式 | 全局视野 + 按需细节，token 消耗可控 |
| 3 | 元素定位 | shape_id 引用 | 确定性标识符 |
| 4 | 工具粒度 | 中等粒度 (~20 个工具) | 平衡灵活性和调用效率 |
| 5 | 图表方案 | 双轨（原生 + matplotlib） | 简单图表可编辑，复杂图表保证视觉质量 |
| 6 | 视觉反馈 | 渲染 + Vision + 规则检查 | 三层互补 |
| 7 | Context 压缩 | tool_result 截断 → 图片移除 → 历史裁剪 | 渐进式降级 |
| 8 | Undo | PPTX 字节快照 | 简单可靠 |
| 9 | 终端预览 | 自动检测协议 | 最大兼容性 |

---

## 十三、MVP 功能优先级

### P0 — 核心功能（MVP 必须）
- [ ] 从自然语言创建 PPT（大纲 → 内容 → 排版）
- [ ] 读取/解析已有 .pptx 文件
- [ ] 编辑已有 PPT（修改文字、替换图片）
- [ ] 基于模板生成
- [ ] 基础图表生成（柱状图、折线图、饼图）
- [ ] PDF 导出
- [ ] CLI 交互式模式

### P1 — 重要功能
- [ ] 内容审查与优化建议
- [ ] 演讲者备注生成
- [ ] 风格/主题切换
- [ ] 预览图渲染 + Vision 反馈
- [ ] 数据文件导入（CSV/Excel）
- [ ] 图片搜索与插入

### P2 — 增强功能
- [ ] AI 图片生成
- [ ] 动画与过渡效果（lxml）
- [ ] 批量生成模式
- [ ] 版本管理
- [ ] 视频导出
- [ ] 网页版演示导出

---

## 十四、MVP 实施节奏

**Phase 1（2 周）— 核心可用**
- ReAct Loop + 5 个基础工具（create/open/save/add_slide/inspect_slide）
- 基础 REPL + 文本工具（set_shape_text/add_textbox）
- 两层 PPT 表示（outline + detail）
- ✅ 可交付：对话创建基础多页 PPT

**Phase 2（2 周）— 视觉增强**
- 图表工具 + 表格工具 + 图片工具
- LibreOffice 预览 + 终端图片显示
- Context 压缩策略
- ✅ 可交付：创建包含图表和表格的完整演示文稿

**Phase 3（2 周）— 生产就绪**
- 模板分析系统
- Vision 增强预览
- Undo/Redo + PDF 导出
- ✅ 可交付：基于用户模板生成专业级 PPT
