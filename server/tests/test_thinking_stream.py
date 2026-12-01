from __future__ import annotations

import asyncio
from datetime import datetime

from server.app.main import _withhold_python_code
from server.app.models import TaskProgressEvent
from server.app.thinking_stream import ThinkingStreamEmitter, extract_non_streaming_thinking


def test_thinking_emitter_streams_reasoning_and_blocks_structured_json() -> None:
    emitted: list[dict] = []

    async def on_event(ev: dict) -> None:
        emitted.append(ev)

    async def run() -> None:
        # 1) 原生 thinking 增量：首块立即送出，收尾发出 completed
        emitter = ThinkingStreamEmitter(
            stream_id="think_1",
            step_id="planning.model",
            title="正在生成操作方案",
            on_event=on_event,
        )
        await emitter.push("先核对订单表字段：", kind="thinking")
        await emitter.push("定位「金额」列在 B 列，准备调用 query_table 汇总。", kind="thinking")
        await emitter.finish()

        # 2) 纯 JSON 结构化终局文本：严禁作为思考流下发
        json_emitter = ThinkingStreamEmitter(
            stream_id="think_json",
            step_id="planning.model",
            title="正在生成操作方案",
            on_event=on_event,
        )
        await json_emitter.push('{"kind": "answer", "message": "总金额 1000"}', kind="text")
        await json_emitter.finish()

    asyncio.run(run())

    stages = [item["thinking"]["stage"] for item in emitted]
    assert stages[0] == "streaming"
    assert stages[-1] == "completed"
    combined_delta = "".join(item["thinking"].get("delta", "") for item in emitted)
    assert "先核对订单表字段" in combined_delta
    assert "query_table" in combined_delta
    assert all(item["thinking"]["streamId"] == "think_1" for item in emitted)


def test_ledger_withholding_strips_thinking_body_before_sqlite() -> None:
    raw_event = {
        "schemaVersion": 1,
        "operationId": "turn-test-thinking-001",
        "sequence": 2,
        "phase": "planning",
        "stepId": "planning.model",
        "status": "progress",
        "title": "正在生成操作方案",
        "thinking": {
            "streamId": "think_turn_001",
            "stage": "streaming",
            "version": 1,
            "delta": "先检查会员编号与金额两列的表头结构",
            "chars": 17,
            "textRetained": True,
            "truncated": False,
        },
        "timestamp": datetime.now().astimezone().isoformat(),
    }
    validated = TaskProgressEvent.model_validate(raw_event).model_dump(mode="json")
    assert validated["thinking"]["delta"] == "先检查会员编号与金额两列的表头结构"

    for_ledger = _withhold_python_code(validated)
    assert "delta" not in for_ledger["thinking"]
    assert "text" not in for_ledger["thinking"]
    assert for_ledger["thinking"]["textRetained"] is False
    assert for_ledger["thinking"]["chars"] == 17


def test_extract_non_streaming_thinking_prefers_reasoning_and_ignores_json() -> None:
    msg_with_reasoning = {
        "role": "assistant",
        "reasoning_content": "先调用 query_table 统计 B 列总和",
        "content": "",
        "tool_calls": [{"id": "c1", "function": {"name": "query_table", "arguments": "{}"}}],
    }
    assert extract_non_streaming_thinking(msg_with_reasoning) == "先调用 query_table 统计 B 列总和"

    msg_json_final = {
        "role": "assistant",
        "content": '{"kind": "answer", "message": "1000"}',
    }
    assert extract_non_streaming_thinking(msg_json_final) == ""
