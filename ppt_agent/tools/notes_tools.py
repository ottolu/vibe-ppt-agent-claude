"""AI-powered speaker notes generation tool."""

from __future__ import annotations

import anthropic

from ppt_agent.tools.base import Tool, ToolResult


class GenerateSpeakerNotesTool(Tool):
    name = "generate_speaker_notes"
    description = "Generate speaker notes for a slide using AI. Reads the slide content and generates contextual speaking notes."
    input_schema = {
        "type": "object",
        "properties": {
            "slide_number": {
                "type": "integer",
                "description": "1-based slide number",
            },
            "style": {
                "type": "string",
                "enum": ["concise", "detailed", "conversational"],
                "description": "Notes style (default concise)",
            },
            "language": {
                "type": "string",
                "description": "Language for notes e.g. 'en', 'zh', 'ja' (default: same as slide content)",
            },
            "additional_context": {
                "type": "string",
                "description": "Extra context or instructions for note generation (optional)",
            },
        },
        "required": ["slide_number"],
    }
    mutates_ppt = True

    async def execute(self, input_data, session) -> ToolResult:
        if not session.has_active_ppt():
            return ToolResult.error("No presentation is currently open")

        handle = session.get_active_ppt()
        slide = handle.get_slide(input_data["slide_number"] - 1)
        if slide is None:
            return ToolResult.error(f"Invalid slide number {input_data['slide_number']}")

        # Extract slide text content
        texts = []
        for shape in slide.shapes:
            if shape.has_text_frame:
                text = shape.text_frame.text.strip()
                if text:
                    texts.append(text)
            if shape.has_table:
                for row in shape.table.rows:
                    row_texts = [cell.text.strip() for cell in row.cells if cell.text.strip()]
                    if row_texts:
                        texts.append(" | ".join(row_texts))

        if not texts:
            return ToolResult.error(f"Slide {input_data['slide_number']} has no text content to generate notes from")

        slide_content = "\n".join(texts)
        style = input_data.get("style", "concise")
        language = input_data.get("language", "")
        additional = input_data.get("additional_context", "")

        style_instructions = {
            "concise": "Write brief, bullet-point speaker notes (3-5 key points). Focus on what to say, not what's on the slide.",
            "detailed": "Write comprehensive speaker notes with full talking points, transitions, and supporting details. Include suggested phrasing.",
            "conversational": "Write natural, conversational speaker notes as if coaching someone to present casually. Include audience engagement tips.",
        }

        prompt = f"""Generate speaker notes for this presentation slide.

Slide content:
{slide_content}

Style: {style_instructions.get(style, style_instructions['concise'])}
{f'Language: Write the notes in {language}.' if language else ''}
{f'Additional context: {additional}' if additional else ''}

Write ONLY the speaker notes, no preamble or explanation."""

        try:
            client = anthropic.Anthropic()
            response = client.messages.create(
                model="claude-sonnet-4-20250514",
                max_tokens=1024,
                messages=[{"role": "user", "content": prompt}],
            )
            notes_text = response.content[0].text.strip()
        except Exception as e:
            return ToolResult.error(f"Failed to generate notes: {e}")

        # Write notes to slide
        notes_slide = slide.notes_slide
        notes_slide.notes_text_frame.text = notes_text

        handle.dirty = True
        preview = notes_text[:200] + "..." if len(notes_text) > 200 else notes_text
        return ToolResult.ok(
            f"Generated {style} speaker notes for slide {input_data['slide_number']}:\n{preview}",
            summary=f"Generated speaker notes for slide {input_data['slide_number']}",
        )
