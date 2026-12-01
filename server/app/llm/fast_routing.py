"""Direct in-process transport for toolless single-turn JSON routing stages.

Eliminates per-stage CLI subprocess cold boots, temporary loopback servers,
and unnecessary extended-thinking latency on ``check_message_understanding``
and ``check_intent`` while preserving identical prompts, credential isolation,
and error classification.
"""
from __future__ import annotations

import asyncio
import json
from typing import Any

import httpx

from ..capabilities import capability_int
from ..openai_sdk_transport import _bounded_error, _parameter_fallback, completion_chunks, completion_url
from . import anthropic
from .config import DEEPSEEK_ANTHROPIC_URL, ModelConnection, ModelNotAvailableError
from .errors import (
    LLMConnectError,
    LLMError,
    LLMHTTPStatusError,
    LLMResponseError,
    LLMTimeoutError,
    LLMTransportError,
    LLMUsageLimitError,
    model_usage_error_code,
)
from .http_pool import get_shared_http_client

# Process-local capability memory: if an endpoint rejects an optional fast-routing
# hint (such as ``thinking`` or ``temperature``) with HTTP 400, remember it so
# future calls skip that parameter upfront with zero extra round-trips.
_UNSUPPORTED_FAST_PARAMS: set[tuple[str, str, str]] = set()
_FAST_HINT_KEYS = ("thinking", "enable_thinking", "reasoning_effort", "temperature")


def _apply_non_thinking_hints(payload: dict[str, Any], *, endpoint: str, model: str, is_anthropic: bool) -> list[str]:
    """Attach safe low-latency hints unless previously rejected by this endpoint."""
    model_lower = model.strip().lower()
    added: list[str] = []

    def allow(param: str) -> bool:
        return (endpoint, model_lower, param) not in _UNSUPPORTED_FAST_PARAMS

    if is_anthropic:
        # Anthropic /v1/messages leaves extended thinking OFF when ``thinking`` is
        # omitted (unlike claude.exe which injects thinking={'type': 'adaptive'}).
        # On DeepSeek's Anthropic endpoint, hybrid reasoner models also honor explicit disable.
        if endpoint.startswith(DEEPSEEK_ANTHROPIC_URL) and allow("thinking"):
            payload["thinking"] = {"type": "disabled"}
            added.append("thinking")
        if "temperature" in payload and not allow("temperature"):
            payload.pop("temperature", None)
        return added

    if model_lower.startswith(("gpt-5", "o1", "o3", "o4")):
        payload.pop("temperature", None)
        if allow("reasoning_effort"):
            payload["reasoning_effort"] = "low"
            added.append("reasoning_effort")
        return added

    if "temperature" in payload and not allow("temperature"):
        payload.pop("temperature", None)

    if any(token in model_lower for token in ("deepseek", "kimi", "moonshot", "glm", "doubao", "seed")):
        if allow("thinking"):
            payload["thinking"] = {"type": "disabled"}
            added.append("thinking")
    elif "qwen" in model_lower:
        if allow("enable_thinking"):
            payload["enable_thinking"] = False
            added.append("enable_thinking")
    return added


def _strip_rejected_fast_params(payload: dict[str, Any], *, endpoint: str, model: str) -> bool:
    model_lower = model.strip().lower()
    removed = False
    for key in _FAST_HINT_KEYS:
        if key in payload:
            payload.pop(key, None)
            _UNSUPPORTED_FAST_PARAMS.add((endpoint, model_lower, key))
            removed = True
    return removed


def _extract_json_choice_text(body: dict[str, Any]) -> str:
    choices = body.get("choices")
    if not isinstance(choices, list) or not choices or not isinstance(choices[0], dict):
        raise LLMResponseError("模型未返回有效的候选响应。")
    choice = choices[0]
    if choice.get("finish_reason") == "length":
        raise LLMUsageLimitError("MODEL_OUTPUT_LIMIT")
    message = choice.get("message")
    if not isinstance(message, dict):
        raise LLMResponseError("模型候选响应缺少消息体。")
    content = message.get("content")
    if isinstance(content, str):
        text = content
    elif isinstance(content, list):
        parts = [
            str(block.get("text", ""))
            for block in content
            if isinstance(block, dict) and block.get("type") == "text"
        ]
        text = "".join(parts)
    else:
        text = ""
    if not text.strip():
        raise LLMResponseError("模型未返回有效文本。")
    return text


async def _collect_openai_stream_text(response: httpx.Response, max_bytes: int) -> str:
    parts: list[str] = []
    finish_reason: str | None = None
    async for chunk in completion_chunks(response, max_bytes):
        if not isinstance(chunk, dict):
            continue
        choices = chunk.get("choices")
        if not isinstance(choices, list) or not choices or not isinstance(choices[0], dict):
            continue
        choice = choices[0]
        delta = choice.get("delta")
        if isinstance(delta, dict):
            content = delta.get("content")
            if isinstance(content, str) and content:
                parts.append(content)
        if choice.get("finish_reason"):
            finish_reason = str(choice["finish_reason"])
    if finish_reason == "length":
        raise LLMUsageLimitError("MODEL_OUTPUT_LIMIT")
    text = "".join(parts)
    if not text.strip():
        raise LLMResponseError("模型未返回有效文本。")
    return text


async def direct_single_turn_text(
    *,
    prompt: str,
    system_prompt: str,
    connection: ModelConnection,
    timeout: float,
    max_tokens: int,
) -> str:
    """Execute a single-turn, zero-tool text call over the shared HTTP pool."""
    if connection.adapter not in {"openai_compatible", "claude_agent_sdk"}:
        raise ModelNotAvailableError("所选模型连接的接口协议不受支持。")

    is_anthropic = connection.adapter == "claude_agent_sdk"
    messages = [
        {"role": "system", "content": system_prompt},
        {"role": "user", "content": prompt},
    ]
    if is_anthropic:
        endpoint = anthropic.messages_url(connection.base_url)
        headers: dict[str, str] = {
            "Content-Type": "application/json",
            "anthropic-version": "2023-06-01",
        }
        if connection.api_key:
            headers["x-api-key"] = connection.api_key
            if connection.base_url == DEEPSEEK_ANTHROPIC_URL:
                headers["Authorization"] = f"Bearer {connection.api_key}"
        payload = anthropic.request_payload(
            {
                "model": connection.model,
                "messages": messages,
                "max_tokens": max_tokens,
                "temperature": 0,
            },
            supports_vision=connection.supports_vision,
            default_max_tokens=max_tokens,
        )
    else:
        endpoint = completion_url(connection.base_url)
        headers = {
            "Content-Type": "application/json",
            "Accept": "text/event-stream, application/json",
        }
        if connection.api_key:
            headers["Authorization"] = f"Bearer {connection.api_key}"
        payload = {
            "model": connection.model,
            "messages": messages,
            "max_tokens": max_tokens,
            "temperature": 0,
            "stream": True,
        }

    _apply_non_thinking_hints(payload, endpoint=endpoint, model=connection.model, is_anthropic=is_anthropic)
    client = get_shared_http_client(url=endpoint)
    max_response_bytes = capability_int("openaiSdkTransport", "maxResponseBytes")
    req_timeout = httpx.Timeout(timeout)

    async with asyncio.timeout(timeout):
        for attempt in range(3):
            response: httpx.Response | None = None
            try:
                request = client.build_request("POST", endpoint, headers=headers, json=payload, timeout=req_timeout)
                response = await client.send(request, stream=not is_anthropic)
                if not response.is_success:
                    raw_error = await _bounded_error(response) if not is_anthropic else response.text[:16384]
                    status = response.status_code
                    await response.aclose()
                    response = None
                    usage_code = "MODEL_QUOTA_EXHAUSTED" if status == 402 else model_usage_error_code(raw_error)
                    if usage_code:
                        raise LLMUsageLimitError(usage_code)
                    if status == 400 and attempt < 2:
                        if not is_anthropic and _parameter_fallback(payload, raw_error):
                            continue
                        if _strip_rejected_fast_params(payload, endpoint=endpoint, model=connection.model):
                            continue
                    err = LLMHTTPStatusError(status, "")
                    if err.retryable and attempt < 1:
                        await asyncio.sleep(0.4)
                        continue
                    raise err

                if is_anthropic:
                    try:
                        body = response.json()
                    except ValueError as error:
                        raise LLMResponseError("模型服务没有返回有效 JSON") from error
                    if not isinstance(body, dict):
                        raise LLMResponseError("模型服务返回的 JSON 顶层不是对象")
                    normalized = anthropic.response_payload(body)
                    return _extract_json_choice_text(normalized)

                content_type = response.headers.get("content-type", "").lower()
                if "text/event-stream" in content_type:
                    return await _collect_openai_stream_text(response, max_response_bytes)
                raw_bytes = bytearray()
                async for part in response.aiter_bytes():
                    raw_bytes.extend(part)
                    if len(raw_bytes) > max_response_bytes:
                        raise LLMResponseError("模型响应超过大小上限。")
                try:
                    body = json.loads(raw_bytes.decode("utf-8"))
                except ValueError as error:
                    raise LLMResponseError("模型服务没有返回有效 JSON") from error
                if not isinstance(body, dict):
                    raise LLMResponseError("模型服务返回的 JSON 顶层不是对象")
                return _extract_json_choice_text(body)
            except TimeoutError as error:
                raise LLMTimeoutError("模型响应超时") from error
            except httpx.TimeoutException as error:
                if attempt < 1:
                    await asyncio.sleep(0.4)
                    continue
                raise LLMTimeoutError("模型响应超时") from error
            except httpx.ConnectError as error:
                if attempt < 1:
                    await asyncio.sleep(0.4)
                    continue
                raise LLMConnectError("无法连接模型服务") from error
            except httpx.HTTPError as error:
                raise LLMTransportError(f"模型服务连接失败：{type(error).__name__}") from error
            finally:
                if response is not None:
                    await response.aclose()
    raise LLMResponseError("模型请求未完成。")
