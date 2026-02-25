"""Context management and compression for conversation history."""

from __future__ import annotations

import json


# Approximate token count (rough: 1 token ≈ 4 chars for English, 2 chars for CJK)
def _estimate_tokens(text: str) -> int:
    ascii_chars = sum(1 for c in text if ord(c) < 128)
    non_ascii = len(text) - ascii_chars
    return (ascii_chars // 4) + (non_ascii // 2) + 1


def _estimate_message_tokens(msg: dict) -> int:
    content = msg.get("content", "")
    if isinstance(content, str):
        return _estimate_tokens(content)
    if isinstance(content, list):
        total = 0
        for block in content:
            if isinstance(block, dict):
                if block.get("type") == "text":
                    total += _estimate_tokens(block.get("text", ""))
                elif block.get("type") == "tool_result":
                    c = block.get("content", "")
                    if isinstance(c, str):
                        total += _estimate_tokens(c)
                    elif isinstance(c, list):
                        total += sum(_estimate_tokens(json.dumps(b)) for b in c)
                elif block.get("type") == "tool_use":
                    total += _estimate_tokens(json.dumps(block.get("input", {})))
                elif block.get("type") == "image":
                    total += 1000  # rough estimate for image tokens
                else:
                    total += _estimate_tokens(json.dumps(block))
            elif isinstance(block, str):
                total += _estimate_tokens(block)
        return total
    return 0


class ContextManager:
    """Manages conversation context with progressive compression."""

    def __init__(
        self,
        max_context_tokens: int = 180_000,
        tool_result_max_chars: int = 8000,
        compress_threshold: float = 0.7,
    ):
        self.max_context_tokens = max_context_tokens
        self.tool_result_max_chars = tool_result_max_chars
        self.compress_threshold = compress_threshold

    def estimate_total_tokens(self, messages: list[dict]) -> int:
        return sum(_estimate_message_tokens(m) for m in messages)

    def maybe_compress(self, messages: list[dict]) -> bool:
        """Compress messages if approaching context limit. Returns True if compressed."""
        total = self.estimate_total_tokens(messages)
        threshold = int(self.max_context_tokens * self.compress_threshold)

        if total < threshold:
            return False

        # Phase 1: Truncate long tool results (keep last 3 turns intact)
        self._truncate_tool_results(messages)

        total = self.estimate_total_tokens(messages)
        if total < threshold:
            return True

        # Phase 2: Remove images from older messages (keep last 2 turns)
        self._remove_old_images(messages)

        total = self.estimate_total_tokens(messages)
        if total < threshold:
            return True

        # Phase 3: Trim oldest message pairs (keep at least first + last 4)
        self._trim_history(messages)
        return True

    def _truncate_tool_results(self, messages: list[dict]):
        """Truncate tool_result content in older messages."""
        # Keep last 6 messages (3 turns) intact
        cutoff = max(0, len(messages) - 6)
        for i in range(cutoff):
            msg = messages[i]
            content = msg.get("content")
            if not isinstance(content, list):
                continue
            for block in content:
                if not isinstance(block, dict):
                    continue
                if block.get("type") == "tool_result":
                    c = block.get("content", "")
                    if isinstance(c, str) and len(c) > self.tool_result_max_chars:
                        block["content"] = (
                            c[: self.tool_result_max_chars]
                            + "\n... [truncated]"
                        )

    def _remove_old_images(self, messages: list[dict]):
        """Remove image blocks from older messages."""
        cutoff = max(0, len(messages) - 4)
        for i in range(cutoff):
            msg = messages[i]
            content = msg.get("content")
            if not isinstance(content, list):
                continue
            msg["content"] = [
                b for b in content
                if not (isinstance(b, dict) and b.get("type") == "image")
            ]

    def _trim_history(self, messages: list[dict]):
        """Remove oldest message pairs, keeping first user message and recent turns."""
        if len(messages) <= 8:
            return
        # Keep first message (initial user request) and last 8 messages
        keep_start = messages[:1]
        keep_end = messages[-8:]
        summary = {
            "role": "user",
            "content": "[Earlier conversation history was compressed to save context space]",
        }
        messages.clear()
        messages.extend(keep_start)
        messages.append(summary)
        messages.extend(keep_end)
