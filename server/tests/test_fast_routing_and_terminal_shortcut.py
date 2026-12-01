from __future__ import annotations

import asyncio
import json
import socket
from pathlib import Path

import httpx
import pytest
import uvicorn
from starlette.applications import Starlette
from starlette.requests import Request
from starlette.responses import JSONResponse, StreamingResponse
from starlette.routing import Route

from server.app import claude_sdk_agent, intent
from server.app.llm import fast_routing
from server.app.llm.config import DEEPSEEK_ANTHROPIC_URL, ModelConnection
from server.app.llm.errors import LLMUsageLimitError
from server.app.llm.http_pool import get_shared_http_client
from server.app.models import MessageUnderstandingRequest, PlanRequest
from server.tests.test_claude_sdk_agent import _intent_request


def setup_function() -> None:
    fast_routing._UNSUPPORTED_FAST_PARAMS.clear()


def test_http_pool_reuses_within_loop_and_isolates_across_loops_and_factories(monkeypatch: pytest.MonkeyPatch) -> None:
    async def check_same_loop() -> int:
        c1 = get_shared_http_client(url="https://api.deepseek.com/v1/chat/completions")
        c2 = get_shared_http_client(url="https://api.openai.com/v1/chat/completions")
        c_local = get_shared_http_client(url="http://127.0.0.1:8765/v1/chat/completions")
        assert c1 is c2
        assert c1 is not c_local
        return id(c1)

    first_id = asyncio.run(check_same_loop())
    second_id = asyncio.run(check_same_loop())
    # Distinct event loops get isolated clients without "Event loop is closed".
    assert first_id != second_id

    original = httpx.AsyncClient
    monkeypatch.setattr(
        httpx,
        "AsyncClient",
        lambda **kw: original(transport=httpx.MockTransport(lambda _r: httpx.Response(200)), **kw),
    )

    async def check_patched() -> None:
        patched = get_shared_http_client(url="https://api.deepseek.com/v1/chat/completions")
        assert id(patched) not in {first_id, second_id}

    asyncio.run(check_patched())


@pytest.mark.parametrize(
    "model,expected_key,expected_val,expect_temp",
    [
        ("deepseek-v4-flash", "thinking", {"type": "disabled"}, True),
        ("kimi-k3", "thinking", {"type": "disabled"}, True),
        ("qwen3-max", "enable_thinking", False, True),
        ("gpt-5-mini", "reasoning_effort", "low", False),
    ],
)
def test_fast_routing_applies_model_family_non_thinking_hints(
    monkeypatch: pytest.MonkeyPatch,
    model: str,
    expected_key: str,
    expected_val: object,
    expect_temp: bool,
) -> None:
    observed: list[dict] = []

    def handler(req: httpx.Request) -> httpx.Response:
        body = json.loads(req.content)
        observed.append(body)
        sse = (
            'data: {"choices":[{"index":0,"delta":{"content":"{\\"kind\\":\\"conversation\\",\\"message\\":\\"你好\\"}"}}]}\n\n'
            'data: {"choices":[{"index":0,"delta":{},"finish_reason":"stop"}]}\n\n'
            "data: [DONE]\n\n"
        )
        return httpx.Response(200, content=sse.encode("utf-8"), headers={"content-type": "text/event-stream"})

    original = httpx.AsyncClient
    monkeypatch.setattr(httpx, "AsyncClient", lambda **kw: original(transport=httpx.MockTransport(handler), **kw))
    conn = ModelConnection("https://gateway.invalid/v1", model, "sk-secret", False, adapter="openai_compatible")
    res = asyncio.run(
        fast_routing.direct_single_turn_text(
            prompt='{"prompt":"你好"}',
            system_prompt="sys",
            connection=conn,
            timeout=10.0,
            max_tokens=2048,
        )
    )
    assert json.loads(res)["kind"] == "conversation"
    assert observed[0][expected_key] == expected_val
    assert ("temperature" in observed[0]) is expect_temp


def test_fast_routing_caches_rejected_hint_and_skips_on_next_call(monkeypatch: pytest.MonkeyPatch) -> None:
    calls: list[dict] = []

    def handler(req: httpx.Request) -> httpx.Response:
        body = json.loads(req.content)
        calls.append(body)
        if "thinking" in body:
            return httpx.Response(
                400,
                json={"error": {"code": "unknown_parameter", "param": "thinking", "message": "thinking not supported sk-secret"}},
            )
        return httpx.Response(
            200,
            json={"choices": [{"message": {"content": '{"kind":"needs_workbook_context","summary":"查表"}'}, "finish_reason": "stop"}]},
        )

    original = httpx.AsyncClient
    monkeypatch.setattr(httpx, "AsyncClient", lambda **kw: original(transport=httpx.MockTransport(handler), **kw))
    conn = ModelConnection("https://strict-relay.invalid/v1", "deepseek-v4-flash", "sk-secret", False, adapter="openai_compatible")

    # First call: 400 on `thinking` -> strips & retries automatically (2 HTTP calls).
    first = asyncio.run(
        fast_routing.direct_single_turn_text(
            prompt="p1", system_prompt="s", connection=conn, timeout=10.0, max_tokens=2048
        )
    )
    assert json.loads(first)["kind"] == "needs_workbook_context"
    assert len(calls) == 2
    assert "thinking" in calls[0] and "thinking" not in calls[1]

    # Second call: capability cache remembers -> 1 HTTP call, zero retry penalty!
    second = asyncio.run(
        fast_routing.direct_single_turn_text(
            prompt="p2", system_prompt="s", connection=conn, timeout=10.0, max_tokens=2048
        )
    )
    assert json.loads(second)["kind"] == "needs_workbook_context"
    assert len(calls) == 3
    assert "thinking" not in calls[2]


@pytest.mark.parametrize("adapter,base_url", [
    ("claude_agent_sdk", "https://api.anthropic.com"),
    ("claude_agent_sdk", DEEPSEEK_ANTHROPIC_URL),
])
def test_fast_routing_anthropic_omits_adaptive_thinking_and_maps_limits(
    monkeypatch: pytest.MonkeyPatch, adapter: str, base_url: str
) -> None:
    observed_headers: list[dict[str, str]] = []
    observed_bodies: list[dict] = []

    def handler(req: httpx.Request) -> httpx.Response:
        observed_headers.append(dict(req.headers))
        body = json.loads(req.content)
        observed_bodies.append(body)
        return httpx.Response(
            200,
            json={
                "type": "message",
                "role": "assistant",
                "content": [{"type": "text", "text": '{"kind":"proceed","summary":"ok","confirmedPrompt":"清空 A1"}'}],
                "stop_reason": "end_turn",
                "usage": {"input_tokens": 10, "output_tokens": 10},
            },
        )

    original = httpx.AsyncClient
    monkeypatch.setattr(httpx, "AsyncClient", lambda **kw: original(transport=httpx.MockTransport(handler), **kw))
    monkeypatch.setattr(claude_sdk_agent, "_state_dir", lambda: Path("C:/outside-repo-test-state") if hasattr(Path("C:/"), "drive") else Path("/tmp/outside-repo-test-state"))
    monkeypatch.setattr(Path, "mkdir", lambda *_a, **_k: None)

    # Also verify check_sdk_intent uses direct_single_turn_text without spawning claude.exe!
    def forbid_query(**_kw: object):
        raise AssertionError("Single-turn intent must not spawn claude.exe subprocess")

    real_sdk = claude_sdk_agent._sdk()
    monkeypatch.setattr(real_sdk, "query", forbid_query)

    conn = ModelConnection(base_url, "deepseek-chat", "secret-token", False, adapter=adapter)
    req = _intent_request()
    req.prompt = "清空 Sheet1!A1"
    res = asyncio.run(intent.check_intent(req, config=conn))
    assert res.kind == "proceed"
    assert len(observed_bodies) == 1
    if base_url == DEEPSEEK_ANTHROPIC_URL:
        assert observed_bodies[0].get("thinking") == {"type": "disabled"}
        assert observed_headers[0].get("authorization") == "Bearer secret-token"
    else:
        assert "thinking" not in observed_bodies[0]


def test_message_understanding_uses_direct_fast_route_without_subprocess(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    def handler(_req: httpx.Request) -> httpx.Response:
        return httpx.Response(
            200,
            json={"choices": [{"message": {"content": '{"kind":"conversation","message":"你好！"}'}, "finish_reason": "stop"}]},
        )

    original = httpx.AsyncClient
    monkeypatch.setattr(httpx, "AsyncClient", lambda **kw: original(transport=httpx.MockTransport(handler), **kw))
    monkeypatch.setattr(claude_sdk_agent, "_state_dir", lambda: tmp_path)
    real_sdk = claude_sdk_agent._sdk()
    monkeypatch.setattr(real_sdk, "query", lambda **_kw: (_ for _ in ()).throw(AssertionError("Must not spawn subprocess")))

    conn = ModelConnection("https://gateway.invalid/v1", "deepseek-v4-flash", "sk-key", False, adapter="openai_compatible")
    out = asyncio.run(intent.check_message_understanding(MessageUnderstandingRequest(prompt="你好"), config=conn))
    assert out.kind == "conversation" and out.message == "你好！"


@pytest.mark.parametrize("mode,expected_code", [
    ("quota", "MODEL_QUOTA_EXHAUSTED"),
    ("truncated_stream", "MODEL_OUTPUT_LIMIT"),
])
def test_fast_routing_preserves_usage_limit_codes_without_leaking_secrets(
    monkeypatch: pytest.MonkeyPatch, mode: str, expected_code: str
) -> None:
    def handler(_req: httpx.Request) -> httpx.Response:
        if mode == "quota":
            return httpx.Response(429, json={"error": {"code": "insufficient_quota", "message": "sk-private-leak"}})
        sse = (
            'data: {"choices":[{"index":0,"delta":{"content":"{\\"kind\\":"}}]}\n\n'
            'data: {"choices":[{"index":0,"delta":{},"finish_reason":"length"}]}\n\n'
            "data: [DONE]\n\n"
        )
        return httpx.Response(200, content=sse.encode("utf-8"), headers={"content-type": "text/event-stream"})

    original = httpx.AsyncClient
    monkeypatch.setattr(httpx, "AsyncClient", lambda **kw: original(transport=httpx.MockTransport(handler), **kw))
    conn = ModelConnection("https://gateway.invalid/v1", "deepseek-v4-flash", "sk-private-leak", False, adapter="openai_compatible")
    with pytest.raises(LLMUsageLimitError) as exc_info:
        asyncio.run(
            fast_routing.direct_single_turn_text(
                prompt="hi", system_prompt="sys", connection=conn, timeout=5.0, max_tokens=128
            )
        )
    assert exc_info.value.code == expected_code
    assert "sk-private-leak" not in str(exc_info.value)


def test_run_sdk_plan_short_circuits_post_terminal_upstream_call_and_preserves_stream_errors(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    upstream_calls: list[dict] = []
    mode = {"kind": "normal"}

    async def fake_chat(req: Request):
        body = json.loads(await req.body())
        upstream_calls.append(body)
        if mode["kind"] == "truncated":
            async def trunc_gen():
                yield b'data: {"choices":[{"index":0,"delta":{"content":"partial"},"finish_reason":"length"}]}\n\n'
                yield b"data: [DONE]\n\n"

            return StreamingResponse(trunc_gen(), media_type="text/event-stream")

        async def ok_gen():
            tc = {
                "choices": [{
                    "index": 0,
                    "delta": {
                        "tool_calls": [{
                            "index": 0,
                            "id": "call_edit_1",
                            "type": "function",
                            "function": {
                                "name": "mcp__excel_bro__plan_range_edit",
                                "arguments": json.dumps({"sheet": "Sheet1", "range": "B1", "operation": "writeValues", "value": 99}),
                            },
                        }]
                    },
                    "finish_reason": "tool_calls",
                }]
            }
            yield f"data: {json.dumps(tc)}\n\n".encode("utf-8")
            yield b"data: [DONE]\n\n"

        return StreamingResponse(ok_gen(), media_type="text/event-stream")

    async def run() -> None:
        sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        sock.bind(("127.0.0.1", 0))
        sock.listen(16)
        sock.setblocking(False)
        port = sock.getsockname()[1]
        srv = uvicorn.Server(
            uvicorn.Config(Starlette(routes=[Route("/v1/chat/completions", fake_chat, methods=["POST"])]), log_level="error")
        )
        srv_task = asyncio.create_task(srv.serve(sockets=[sock]))
        while not srv.started:
            await asyncio.sleep(0.005)
        try:
            monkeypatch.setattr(claude_sdk_agent, "_state_dir", lambda: tmp_path)
            conn = ModelConnection(f"http://127.0.0.1:{port}/v1", "deepseek-v4-flash", "k", False, adapter="openai_compatible")
            pr = PlanRequest.model_validate({
                "prompt": "向 Sheet1 B1 写入 99",
                "planningGoal": "write_preview",
                "planningReadPolicy": "none",
                "hostId": "excel-office",
                "hostVersion": "16.0",
                "selfReportedActions": ["writeValues"],
                "workbook": {
                    "name": "book.xlsx",
                    "capturedAt": "2026-12-01T00:00:00Z",
                    "activeWorksheet": "Sheet1",
                    "worksheets": [{"name": "Sheet1", "usedRange": "A1:B3", "rowCount": 3, "columnCount": 2, "headers": ["A", "B"], "dataRows": []}],
                },
            })
            result = await claude_sdk_agent.run_sdk_plan(pr, conn)
            assert result.kind == "plan"
            # Terminal tool succeeded on call #1; post-tool confirmation was short-circuited locally!
            assert len(upstream_calls) == 1

            # Also verify an upstream stream error (MODEL_OUTPUT_LIMIT) is preserved even if claude.exe retries stream=False!
            upstream_calls.clear()
            mode["kind"] = "truncated"
            with pytest.raises(LLMUsageLimitError) as exc_info:
                await claude_sdk_agent.run_sdk_plan(pr, conn)
            assert exc_info.value.code == "MODEL_OUTPUT_LIMIT"
        finally:
            srv.should_exit = True
            await srv_task
            sock.close()

    asyncio.run(run())


def test_intent_normalizes_whole_column_range_and_null_defaults_and_recognizes_total_amount() -> None:
    from server.app.models import IntentCheckRequest

    assert intent.is_explicit_read_only_query("B列的总金额是 多少") is True

    req = IntentCheckRequest.model_validate({
        "prompt": "B列的总金额是 多少",
        "scope": {
            "workbookName": "Python验收-WPS-重建.xlsx",
            "sourceMode": "workbook",
            "selectionMode": "auto",
            "activeWorksheet": "会员表",
            "totalWorksheetCount": 3,
            "worksheetNames": ["汇总表", "会员表", "订单表"],
            "sheets": [{"name": "会员表", "usedRange": "A1:C6", "rowCount": 6, "columnCount": 3, "headers": ["会员编号", "会员", "等级"]}],
        },
    })
    raw_whole_col = json.dumps({
        "kind": "tool_request",
        "summary": "统计会员表 B 列总金额",
        "planningGoal": "read_only",
        "confirmedPrompt": "统计会员表 B 列的总金额",
        "request": {
            "id": "",
            "tool": "query_table",
            "arguments": {
                "mode": "aggregate",
                "scope": None,
                "range": "会员表!B:B",
                "sheets": None,
                "fields": None,
                "filters": None,
                "groupBy": None,
                "sortDirection": None,
                "limit": None,
                "metrics": [{"operation": "sum", "field": "会员", "outputName": ""}],
            },
        },
    }, ensure_ascii=False)
    parsed = intent._parse_model_response(raw_whole_col, req)
    assert parsed.kind == "tool_request"
    assert parsed.request.arguments.range == "会员表!B1:B6"
    assert parsed.request.arguments.metrics[0].outputName == "会员_sum"
    assert parsed.sourceAuthorization is None

    # Unselected sibling sheet named with whole-column shorthand preserves sourceAuthorization!
    raw_unselected = json.dumps({
        "kind": "tool_request",
        "summary": "统计订单表 B 列总金额",
        "planningGoal": "read_only",
        "confirmedPrompt": "统计订单表 B 列的总金额",
        "request": {
            "id": "q1",
            "tool": "query_table",
            "arguments": {
                "mode": "aggregate",
                "range": "订单表!B:B",
                "metrics": [{"operation": "sum", "field": "金额", "outputName": "总金额"}],
            },
        },
    }, ensure_ascii=False)
    parsed_unselected = intent._parse_model_response(raw_unselected, req)
    assert parsed_unselected.kind == "tool_request"
    assert parsed_unselected.request.arguments.range is None
    assert parsed_unselected.request.arguments.sheets == ["订单表"]
    assert parsed_unselected.sourceAuthorization is not None
    assert parsed_unselected.sourceAuthorization.missingSheets == ["订单表"]


def test_query_bridge_marks_all_null_aggregate_without_leaking_values() -> None:
    from server.app.agent_tools import project_query_receipt
    from server.app.models import DataToolResult
    from server.app.task_bridge import BridgeBinding, ToolBridgeSession
    from server.tests.test_claude_sdk_agent import _plan_request

    pr = _plan_request().model_copy(update={"hostId": "excel-office", "planningGoal": "read_only"})
    pr.workbook.workbookIdentity = "url:file:///book.xlsx"
    pr.workbook.sourceFingerprint = "fp-1"
    binding = BridgeBinding.from_request(pr, task_id="turn-null-check")
    session = ToolBridgeSession(binding, on_request=None)

    async def check() -> None:
        req_task = asyncio.create_task(
            session.request("query_table", {"mode": "aggregate", "metrics": [{"operation": "sum", "field": "会员", "outputName": "总金额"}]})
        )
        await asyncio.sleep(0)
        pending_call = session.pending_calls[0]
        session.deliver(
            operation_id=pending_call["operationId"],
            request_fingerprint=pending_call["requestFingerprint"],
            host_id="excel-office",
            workbook_name=pr.workbook.name,
            workbook_identity="url:file:///book.xlsx",
            source_fingerprint="fp-1",
            result=DataToolResult.model_validate({
                "requestId": "q1",
                "tool": "query_table",
                "title": "分组统计结果",
                "headers": ["B列总金额"],
                "rows": [[None]],
                "sourceSheets": ["Sheet1"],
                "scannedRows": 5,
                "complete": True,
                "calculation": "sum",
                "warnings": ["PRIVATE_TEXT_SENTINEL"],
            }),
            error_code=None,
        )
        raw_receipt = await req_task
        projected = project_query_receipt(raw_receipt)
        assert projected["structure"]["allNull"] is True
        assert "PRIVATE_TEXT_SENTINEL" not in json.dumps(projected, ensure_ascii=False)

    asyncio.run(check())


