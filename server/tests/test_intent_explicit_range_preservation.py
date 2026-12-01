"""Regression tests for explicit A1 range preservation and unconfirmed count/header hallucination guards in check_intent."""
from __future__ import annotations

import asyncio
import json

import pytest

from server.app.intent import INTENT_SYSTEM_PROMPT, check_intent
from server.app.models import IntentCheckRequest
from server.tests.test_claude_sdk_agent import _connection
from server.tests.test_intent_read_only_routing import _FakeClient, _install_client


def _wps_smoke_scope(sheet_name: str = "冒烟", used_range: str = "A1:B3", row_count: int = 3, col_count: int = 2) -> dict:
    return {
        "workbookName": "SMOKE-WPS-RC3.xlsx",
        "sourceMode": "workbook",
        "selectionMode": "manual",
        "activeWorksheet": sheet_name,
        "selectedRange": "$A$1",
        "totalWorksheetCount": 2,
        "worksheetNames": [sheet_name, "对照"],
        "sheets": [
            {
                "name": sheet_name,
                "usedRange": used_range,
                "rowCount": row_count,
                "columnCount": col_count,
                "headers": ["项目", "金额"],
            }
        ],
    }


def test_rc3_wps_b2_b3_sum_does_not_inject_false_three_cells_or_header_assumption(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Reproduces WPS turn-9c5e7f7d5a4b4e60a5e2ad8a888a87a9:
    User asked '请计算当前表 B2:B3 的合计' on a 3-row sheet (A1:B3), and the intent model
    fabricated '把这 3 个单元格作为无表头数据' into confirmedPrompt.
    """
    user_prompt = "请计算当前表 B2:B3 的合计"
    req = IntentCheckRequest.model_validate(
        {
            "prompt": user_prompt,
            "taskContext": {"schemaVersion": 1, "originalPrompt": user_prompt, "confirmations": []},
            "scope": _wps_smoke_scope(),
        }
    )
    hallucinated_intent_output = {
        "kind": "tool_request",
        "planningGoal": "read_only",
        "summary": "读取冒烟表 B2:B3 并计算合计",
        "confirmedPrompt": "读取当前工作表「冒烟」的 B2:B3 区域，把这 3 个单元格作为无表头数据，计算其金额合计并展示结果，不写入工作簿。",
        "request": {
            "id": "sum-b2b3",
            "tool": "query_table",
            "arguments": {
                "mode": "aggregate",
                "scope": "selected",
                "range": "冒烟!B2:B3",
                "hasHeaders": False,
                "metrics": [{"operation": "sum", "field": "列1", "outputName": "合计"}],
            },
        },
    }
    client = _FakeClient([hallucinated_intent_output])
    _install_client(monkeypatch, client)

    result = asyncio.run(check_intent(req, config=_connection()))

    assert result.kind == "tool_request"
    assert result.request.arguments.range == "冒烟!B2:B3"
    assert result.confirmedPrompt == user_prompt
    assert "3 个单元格" not in result.confirmedPrompt
    assert "无表头" not in result.confirmedPrompt


def test_different_2d_range_c4_e7_preserves_range_and_uses_deterministic_geometry_on_followup(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Generalization test on C4:E7 (4 rows x 3 cols = 12 cells, NOT B2:B3):
    1) Self-contained prompt '请计算销售明细 C4:E7 的合计' keeps exact user prompt & rejects wrong arguments.range.
    2) Elliptical follow-up '那 D5:F8 呢？' (4x3 = 12 cells) strips unrequested '无表头数据' / wrong count '9 个单元格'.
    """
    # Part 1: Self-contained C4:E7 prompt + first attempt wrong arguments.range (A1:E20) -> repaired on retry
    prompt_c4_e7 = "请计算销售明细 C4:E7 的合计"
    req1 = IntentCheckRequest.model_validate(
        {
            "prompt": prompt_c4_e7,
            "scope": _wps_smoke_scope(sheet_name="销售明细", used_range="A1:E20", row_count=20, col_count=5),
        }
    )
    bad_range_attempt = {
        "kind": "tool_request",
        "planningGoal": "read_only",
        "summary": "整表合计",
        "confirmedPrompt": "读取销售明细 A1:E20 把这 20 个单元格作为无表头数据求和",
        "request": {
            "id": "q1",
            "tool": "query_table",
            "arguments": {
                "mode": "aggregate",
                "scope": "selected",
                "range": "销售明细!A1:E20",
                "metrics": [{"operation": "sum", "field": "列1", "outputName": "合计"}],
            },
        },
    }
    good_range_with_bad_paraphrase = {
        "kind": "tool_request",
        "planningGoal": "read_only",
        "summary": "计算 C4:E7 合计",
        "confirmedPrompt": "读取工作表「销售明细」的 C4:E7 区域，把这 20 个单元格作为无表头数据，计算合计。",
        "request": {
            "id": "q1",
            "tool": "query_table",
            "arguments": {
                "mode": "aggregate",
                "scope": "selected",
                "range": "销售明细!C4:E7",
                "hasHeaders": False,
                "metrics": [{"operation": "sum", "field": "列1", "outputName": "合计"}],
            },
        },
    }
    client1 = _FakeClient([bad_range_attempt, good_range_with_bad_paraphrase])
    _install_client(monkeypatch, client1)

    res1 = asyncio.run(check_intent(req1, config=_connection()))
    assert res1.kind == "tool_request"
    assert len(client1.calls) == 2
    assert res1.request.arguments.range == "销售明细!C4:E7"
    assert res1.confirmedPrompt == prompt_c4_e7

    # Part 2: Elliptical follow-up '那 D5:F8 呢？' (D5:F8 = 4 rows x 3 cols = 12 cells)
    req2 = IntentCheckRequest.model_validate(
        {
            "prompt": "那 D5:F8 呢？",
            "conversation": [
                {"role": "user", "text": prompt_c4_e7},
                {"role": "assistant", "text": "已计算 C4:E7 的合计。"},
            ],
            "priorIntent": {"confirmedPrompt": prompt_c4_e7},
            "scope": _wps_smoke_scope(sheet_name="销售明细", used_range="A1:F20", row_count=20, col_count=6),
        }
    )
    followup_output = {
        "kind": "tool_request",
        "planningGoal": "read_only",
        "summary": "计算 D5:F8 合计",
        "confirmedPrompt": "读取工作表「销售明细」的 D5:F8 区域，把这 9 个单元格作为无表头数据，计算这 9 个单元格的合计。",
        "request": {
            "id": "q2",
            "tool": "query_table",
            "arguments": {
                "mode": "aggregate",
                "scope": "selected",
                "range": "销售明细!D5:F8",
                "hasHeaders": False,
                "metrics": [{"operation": "sum", "field": "列1", "outputName": "合计"}],
            },
        },
    }
    client2 = _FakeClient([followup_output])
    _install_client(monkeypatch, client2)

    res2 = asyncio.run(check_intent(req2, config=_connection()))
    assert res2.kind == "tool_request"
    assert "D5:F8" in res2.confirmedPrompt
    assert "无表头" not in res2.confirmedPrompt
    assert "9 个单元格" not in res2.confirmedPrompt
    assert "12 个单元格" in res2.confirmedPrompt


def test_genuinely_self_contradictory_user_prompt_still_clarifies(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """When the user's OWN original wording contradicts the explicit range (e.g. 'B2:B3 这 3 个单元格'
    or 'C4:E6 这 12 个单元格' where C4:E6 is 9 cells), clarification MUST be preserved even if
    the model either returns clarification OR mistakenly tries to proceed with tool_request!
    """
    # 1) Model returns clarification -> preserved
    contradictory_b2_b3 = "请计算当前表 B2:B3 这 3 个单元格的合计"
    req_a = IntentCheckRequest.model_validate(
        {"prompt": contradictory_b2_b3, "scope": _wps_smoke_scope()}
    )
    model_clarification = {
        "kind": "clarification",
        "clarification": {
            "id": "user-range-conflict",
            "summary": "B2:B3 只有 2 个单元格，与“3 个单元格”不一致",
            "question": "B2:B3 实际包含 2 个单元格，请确认要计算的范围：",
            "reason": "原需求同时指定了 B2:B3 与 3 个单元格。",
            "scopeLabel": "",
            "options": [
                {
                    "id": "use-b2-b3",
                    "label": "按 B2:B3（2 个单元格）计算",
                    "description": "只计算 B2 和 B3。",
                    "resolution": "请计算当前表 B2:B3 的合计",
                    "resolutionMode": "replace",
                    "action": "resolve",
                },
                {
                    "id": "use-b1-b3",
                    "label": "按 B2:B4（3 个单元格）计算",
                    "description": "计算从 B2 开始的 3 个单元格。",
                    "resolution": "请计算当前表 B2:B4 的合计",
                    "resolutionMode": "replace",
                    "action": "resolve",
                },
            ],
        },
    }
    client_a = _FakeClient([model_clarification])
    _install_client(monkeypatch, client_a)
    res_a = asyncio.run(check_intent(req_a, config=_connection()))
    assert res_a.kind == "clarification"

    # 2) Model misses 2D arithmetic on 'C4:E6 这 12 个单元格' (C4:E6 = 3x3 = 9 cells != 12) and returns tool_request -> deterministic clarification!
    contradictory_c4_e6 = "请计算销售明细 C4:E6 这 12 个单元格的合计"
    req_b = IntentCheckRequest.model_validate(
        {
            "prompt": contradictory_c4_e6,
            "scope": _wps_smoke_scope(sheet_name="销售明细", used_range="A1:F20", row_count=20, col_count=6),
        }
    )
    blind_tool_request = {
        "kind": "tool_request",
        "planningGoal": "read_only",
        "summary": "计算 C4:E6",
        "confirmedPrompt": "计算销售明细 C4:E6 的合计",
        "request": {
            "id": "q-blind",
            "tool": "query_table",
            "arguments": {
                "mode": "aggregate",
                "scope": "selected",
                "range": "销售明细!C4:E6",
                "hasHeaders": False,
                "metrics": [{"operation": "sum", "field": "列1", "outputName": "合计"}],
            },
        },
    }
    client_b = _FakeClient([blind_tool_request, blind_tool_request])
    _install_client(monkeypatch, client_b)
    res_b = asyncio.run(check_intent(req_b, config=_connection()))
    assert res_b.kind == "clarification"
    assert "9" in res_b.clarification.question or "9" in res_b.clarification.reason
    assert "12" in res_b.clarification.question or "12" in res_b.clarification.reason

    assert "A1:B5 里五个数" not in INTENT_SYSTEM_PROMPT
