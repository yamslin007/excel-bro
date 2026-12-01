"""三格接管接线的**显式测试入口**（测试专用，不是生产模块，也不给生产加旁路开关）。

由 ``outputs/wps-a1-takeover-wiring-20261126/run.mjs`` 启动，只绑回环地址。

它与 ``server/tests/online_entry.py`` 的差别只有一点：**固定模型替身产出的不是
Python 分析链，而是一次 `plan_literal_edits` 调用**——三格固定输入
（结果1!B2=24、结果2!E7=135、结果3!H12=99）。除此之外全部走真实实现：
真实路由、真实工具处理、真实计划编译（`compile_plan_tool`，含逐表授权校验与
动作能力校验）、真实桥、真实账本。

为什么这算"不调模型"：本轮唯一被替代的环节是**推理**。替身只产出工具调用，
不调用任何内部函数去绕过分派、校验或编译；三格的值来自已落盘的
``outputs/wps-a1-takeover-20261126/plan.json``，不是模型现编。

环境变量
--------
``EB_ONLINE_PORT``      绑定的回环端口（必填）
``EB_ONLINE_LOG``       日志落盘路径（可选；同时写到 stdout）
``AI_BASE_URL`` / ``AI_MODEL``  模型连接。真实端点**不会被访问**：推理已被替身
                        接住，配置只是为了让模型目录 / 健康检查可用。
"""

from __future__ import annotations

import json
import os
import pathlib
import sys
import time

REPO_ROOT = pathlib.Path(__file__).resolve().parents[2]
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

# Explicit test entry: transport is replaced below; no external endpoint is used.
os.environ["AI_BASE_URL"] = "https://api.deepseek.com/v1"
os.environ.setdefault("AI_MODEL", "takeover-test-model")

PROMPT = "只改这三格：在「结果1」的 B2 填入 24，在「结果2」的 E7 填入 135，在「结果3」的 H12 填入 99。保留其余单元格。"

#: 与 ``outputs/wps-a1-takeover-20261126/plan.json`` 同一份内容（三个独立单格写入）。
EDITS = [
    {"sheet": "结果1", "range": "B2", "value": 24},
    {"sheet": "结果2", "range": "E7", "value": 135},
    {"sheet": "结果3", "range": "H12", "value": 99},
]

_LOG_FILE = os.environ.get("EB_ONLINE_LOG")


def log(message: str) -> None:
    line = f"[takeover-server] {message}"
    print(line, flush=True)
    if _LOG_FILE:
        with open(_LOG_FILE, "a", encoding="utf-8") as handle:
            handle.write(f"{time.strftime('%H:%M:%S')} {line}\n")


_USAGE = {"prompt_tokens": 1, "completion_tokens": 1, "total_tokens": 2}


def _completion(content: str | None, tool_calls: list[dict[str, object]] | None = None):
    message: dict[str, object] = {"role": "assistant", "content": content}
    if tool_calls:
        message["tool_calls"] = tool_calls
    payload = {
        "choices": [
            {"message": message, "finish_reason": "tool_calls" if tool_calls else "stop"}
        ],
        "usage": dict(_USAGE),
    }
    return payload, dict(_USAGE)


def _tool_call(name: str, arguments: dict[str, object], call_id: str):
    return _completion(
        None,
        [
            {
                "id": call_id,
                "type": "function",
                "function": {
                    "name": name,
                    "arguments": json.dumps(arguments, ensure_ascii=False),
                },
            }
        ],
    )


def _planning_call(messages: list[dict[str, object]]):
    """一步到位：直接给三格字面写入计划。

    这里刻意**不**做"先读表再决定"，因为本轮输入是固定三格；读取工作表只会
    多出一次与被验机制无关的桥往返。
    """
    return _tool_call("plan_literal_edits", {"edits": EDITS}, "call-literal-1")


def _install_model_double() -> None:
    from types import SimpleNamespace
    from server.app import claude_sdk_agent

    class Result:
        is_error = False
        subtype = "success"
        api_error_status = None

        def __init__(self, content=""):
            self.result = content

    class FixedSdk:
        ResultMessage = Result
        CLINotFoundError = type("CLINotFoundError", (Exception,), {})
        CLIConnectionError = type("CLIConnectionError", (Exception,), {})
        ProcessError = type("ProcessError", (Exception,), {})
        ResultError = type("ResultError", (Exception,), {})
        CLIJSONDecodeError = type("CLIJSONDecodeError", (Exception,), {})

        def ClaudeAgentOptions(self, **kwargs):
            return SimpleNamespace(**kwargs)

        def tool(self, name, description, schema):
            return lambda handler: SimpleNamespace(name=name, handler=handler)

        def create_sdk_mcp_server(self, *, name, version, tools):
            return {tool.name: tool for tool in tools}

        async def query(self, *, prompt, options):
            system = options.system_prompt
            if "先理解消息" in system:
                yield Result(
                    json.dumps(
                        {"kind": "needs_workbook_context", "summary": "按固定三格写入常量"}
                    )
                )
                return
            if "判断用户是在普通交谈" in system:
                yield Result(
                    json.dumps(
                        {
                            "kind": "proceed",
                            "summary": "按固定三格写入常量",
                            "confirmedPrompt": PROMPT,
                        }
                    )
                )
                return
            # 规划阶段：只产出工具调用，真正的编译与校验由注册的 MCP handler 完成。
            payload, _usage = _planning_call([])
            calls = payload["choices"][0]["message"].get("tool_calls", [])
            if not calls:
                raise RuntimeError("接管固定序列没有产出工具调用")
            call = calls[0]["function"]
            tool = options.mcp_servers["excel_bro"][call["name"]]
            receipt = await tool.handler(json.loads(call["arguments"]))
            if receipt.get("is_error"):
                raise RuntimeError(f"接管固定序列的工具被拒：{call['name']}")
            log("model: plan_literal_edits 已提交并完成本端校验")
            yield Result()

    claude_sdk_agent._sdk = lambda: FixedSdk()


def _watch(app) -> None:
    watched = ("/api/turn", "/api/turn/stream")

    @app.middleware("http")
    async def log_turn_traffic(request, call_next):
        response = await call_next(request)
        if request.url.path in watched:
            log(f"http {request.method} {request.url.path} -> {response.status_code}")
        return response

    async def log_scenario() -> None:
        log(f"edits={json.dumps(EDITS, ensure_ascii=False)}")

    app.add_event_handler("startup", log_scenario)


def main() -> int:
    port = os.environ.get("EB_ONLINE_PORT")
    if not port:
        log("EB_ONLINE_PORT 未设置，拒绝启动")
        return 2

    _install_model_double()

    from server.app.main import app  # noqa: E402  必须在替身装好之后导入

    _watch(app)

    import uvicorn  # noqa: E402

    log(f"listening on 127.0.0.1:{port}")
    uvicorn.run(app, host="127.0.0.1", port=int(port), log_level="warning")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
