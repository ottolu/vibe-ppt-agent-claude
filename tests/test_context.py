"""Tests for context management and compression."""

from __future__ import annotations

from ppt_agent.core.context import ContextManager, _estimate_tokens, _estimate_message_tokens


class TestTokenEstimation:
    def test_ascii_text(self):
        tokens = _estimate_tokens("hello world")
        assert tokens > 0
        # ~11 chars / 4 = ~3 tokens
        assert tokens < 10

    def test_cjk_text(self):
        tokens = _estimate_tokens("你好世界")
        assert tokens > 0
        # 4 CJK chars / 2 = 2 tokens
        assert tokens >= 2

    def test_empty_string(self):
        tokens = _estimate_tokens("")
        assert tokens == 1  # +1 baseline

    def test_message_tokens_string(self):
        msg = {"role": "user", "content": "Hello, how are you?"}
        tokens = _estimate_message_tokens(msg)
        assert tokens > 0

    def test_message_tokens_list(self):
        msg = {
            "role": "assistant",
            "content": [
                {"type": "text", "text": "Here is the result"},
                {"type": "tool_use", "id": "t1", "name": "test", "input": {"key": "value"}},
            ],
        }
        tokens = _estimate_message_tokens(msg)
        assert tokens > 0

    def test_message_tokens_tool_result(self):
        msg = {
            "role": "user",
            "content": [
                {"type": "tool_result", "tool_use_id": "t1", "content": "Some result text"},
            ],
        }
        tokens = _estimate_message_tokens(msg)
        assert tokens > 0

    def test_message_tokens_image(self):
        msg = {
            "role": "user",
            "content": [
                {"type": "image", "source": {"type": "base64", "data": "abc"}},
            ],
        }
        tokens = _estimate_message_tokens(msg)
        assert tokens == 1000  # rough image estimate

    def test_message_tokens_empty(self):
        msg = {"role": "user", "content": ""}
        tokens = _estimate_message_tokens(msg)
        assert tokens == 1  # empty string baseline


class TestContextCompression:
    def test_no_compression_under_threshold(self):
        cm = ContextManager(max_context_tokens=10000)
        messages = [
            {"role": "user", "content": "Hello"},
            {"role": "assistant", "content": "Hi there"},
        ]
        result = cm.maybe_compress(messages)
        assert result is False
        assert len(messages) == 2

    def test_phase1_truncate_tool_results(self):
        cm = ContextManager(max_context_tokens=100, tool_result_max_chars=20)
        # Build messages that exceed threshold
        messages = []
        for i in range(10):
            messages.append({"role": "user", "content": [
                {"type": "tool_result", "tool_use_id": f"t{i}", "content": "x" * 1000},
            ]})
            messages.append({"role": "assistant", "content": "ok"})

        cm.maybe_compress(messages)
        # Older tool results should be truncated
        first_tool = messages[0]["content"][0]
        assert len(first_tool["content"]) < 1000

    def test_phase2_remove_images(self):
        cm = ContextManager(max_context_tokens=100)
        messages = []
        for i in range(10):
            messages.append({
                "role": "user",
                "content": [
                    {"type": "text", "text": "x" * 500},
                    {"type": "image", "source": {"type": "base64", "data": "abc"}},
                ],
            })
            messages.append({"role": "assistant", "content": "ok"})

        cm.maybe_compress(messages)
        # Older messages should have images removed
        old_msg = messages[0]
        if isinstance(old_msg["content"], list):
            image_blocks = [b for b in old_msg["content"] if isinstance(b, dict) and b.get("type") == "image"]
            assert len(image_blocks) == 0

    def test_phase3_trim_history(self):
        cm = ContextManager(max_context_tokens=50)
        messages = []
        for i in range(20):
            messages.append({"role": "user", "content": "x" * 500})
            messages.append({"role": "assistant", "content": "y" * 500})

        original_len = len(messages)
        cm.maybe_compress(messages)
        assert len(messages) < original_len

    def test_estimate_total_tokens(self):
        cm = ContextManager()
        messages = [
            {"role": "user", "content": "Hello world"},
            {"role": "assistant", "content": "Hi there, how can I help?"},
        ]
        total = cm.estimate_total_tokens(messages)
        assert total > 0

    def test_empty_messages(self):
        cm = ContextManager()
        result = cm.maybe_compress([])
        assert result is False

    def test_trim_preserves_first_and_last(self):
        cm = ContextManager(max_context_tokens=50)
        messages = [{"role": "user", "content": "FIRST MESSAGE"}]
        for i in range(20):
            messages.append({"role": "assistant", "content": "x" * 500})
            messages.append({"role": "user", "content": "y" * 500})

        cm.maybe_compress(messages)
        # First message should be preserved
        assert messages[0]["content"] == "FIRST MESSAGE"
        # Should have compression marker
        has_marker = any(
            "compressed" in str(m.get("content", "")).lower()
            for m in messages
        )
        assert has_marker
