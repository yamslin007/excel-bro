"""模型实时思考流（Thinking Stream）增量聚合与安全投影。

边界纪律：
- 只承载规划/分析阶段的思考文本（`reasoning_content` / `thinking` 及工具调用前的自然语言推理简述）；
- 自动拦截以 `{`、`[` 或代码块开头的结构化 JSON 提交文本，避免把终局 JSON 载荷当作思考过程展示；
- 仅经 `on_event` 推送实时 SSE，由 `main._withhold_python_code` 在写入 SQLite 账本前剥离 `delta` / `text`，
  不进入持久化检查点，也不作为恢复契约或本地核实事实。
"""
from __future__ import annotations

import time
from collections.abc import Awaitable, Callable
from typing import Any

from .capabilities import capability_int


def _looks_like_structured_payload(text: str) -> bool:
    stripped = text.lstrip()
    if not stripped:
        return False
    return stripped.startswith(("{", "[", "```"))


class ThinkingStreamEmitter:
    """将高频 token 增量聚合成受控频率的 `TaskProgressEvent.thinking` 帧。"""

    def __init__(
        self,
        *,
        stream_id: str,
        step_id: str,
        title: str,
        on_event: Callable[[dict[str, Any]], Awaitable[None]] | None,
        phase: str = "planning",
        active_gate: Callable[[], bool] | None = None,
    ) -> None:
        self.stream_id = stream_id
        self.step_id = step_id
        self.title = title
        self._on_event = on_event
        self.phase = phase
        self._active_gate = active_gate

        self._max_per_event = capability_int("thinkingStream", "maxCharsPerEvent")
        self._max_total = capability_int("thinkingStream", "maxTotalChars")
        self._flush_interval_s = capability_int("thinkingStream", "flushIntervalMs") / 1000.0

        self._version = 0
        self._total_chars = 0
        self._truncated = False
        self._pending: list[str] = []
        self._pending_chars = 0
        self._last_flush_at = 0.0
        self._has_native_thinking = False
        self._text_prefix = ""
        self._text_blocked = False
        self._finished = False

    @property
    def emitted(self) -> bool:
        return self._version > 0

    def reset_turn_text_guard(self) -> None:
        """新一轮内部模型请求开始时重置普通文本前缀判别（保留已有思考轨迹并换行分隔）。"""
        self._text_prefix = ""
        self._text_blocked = False

    async def push(self, chunk: str, *, kind: str = "thinking") -> None:
        if self._on_event is None or self._finished or not chunk:
            return
        if self._active_gate is not None and not self._active_gate():
            return

        if kind == "thinking":
            if not self._has_native_thinking and self._total_chars > 0:
                chunk = "\n" + chunk
            self._has_native_thinking = True
        else:
            # 已有原生 reasoning_content/thinking 时，不再把普通 content 混入思考流。
            if self._has_native_thinking or self._text_blocked:
                return
            if len(self._text_prefix) < 32:
                self._text_prefix += chunk
                if _looks_like_structured_payload(self._text_prefix):
                    self._text_blocked = True
                    self._pending.clear()
                    self._pending_chars = 0
                    return
                if not self._text_prefix.strip():
                    return

        if self._truncated:
            return

        remaining = self._max_total - self._total_chars - self._pending_chars
        if remaining <= 0:
            self._truncated = True
            await self.flush()
            return

        accepted = chunk if len(chunk) <= remaining else chunk[:remaining]
        if len(accepted) < len(chunk):
            self._truncated = True
        self._pending.append(accepted)
        self._pending_chars += len(accepted)

        now = time.monotonic()
        is_first_meaningful = self._version == 0 and bool("".join(self._pending).strip())
        if (
            is_first_meaningful
            or self._pending_chars >= self._max_per_event
            or (now - self._last_flush_at) >= self._flush_interval_s
        ):
            await self.flush()

    async def flush(self) -> None:
        if self._on_event is None or self._finished or not self._pending:
            return
        raw = "".join(self._pending)
        self._pending.clear()
        self._pending_chars = 0
        if not raw:
            return

        while raw:
            piece = raw[: self._max_per_event]
            raw = raw[self._max_per_event :]
            self._version += 1
            self._total_chars += len(piece)
            self._last_flush_at = time.monotonic()
            await self._on_event(
                {
                    "phase": self.phase,
                    "stepId": self.step_id,
                    "status": "progress",
                    "title": self.title,
                    "thinking": {
                        "streamId": self.stream_id,
                        "stage": "streaming",
                        "version": self._version,
                        "delta": piece,
                        "chars": self._total_chars,
                        "textRetained": True,
                        "truncated": self._truncated and not raw,
                    },
                }
            )

    async def finish(self) -> None:
        if self._finished:
            return
        await self.flush()
        self._finished = True
        if self._on_event is None or self._version == 0:
            return
        self._version += 1
        await self._on_event(
            {
                "phase": self.phase,
                "stepId": self.step_id,
                "status": "progress",
                "title": self.title,
                "thinking": {
                    "streamId": self.stream_id,
                    "stage": "completed",
                    "version": self._version,
                    "chars": self._total_chars,
                    "textRetained": True,
                    "truncated": self._truncated,
                },
            }
        )


def extract_non_streaming_thinking(message: dict[str, Any]) -> str:
    """从非流式响应消息中提取思考文本（原生 reasoning_content 或工具调用前的简短推理说明）。"""
    reasoning = message.get("reasoning_content")
    if isinstance(reasoning, str) and reasoning.strip():
        return reasoning.strip()
    tool_calls = message.get("tool_calls") or []
    content = message.get("content")
    if tool_calls and isinstance(content, str):
        cleaned = content.strip()
        if cleaned and not _looks_like_structured_payload(cleaned):
            return cleaned
    return ""
