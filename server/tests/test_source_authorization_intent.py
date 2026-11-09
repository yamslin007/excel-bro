import asyncio
import json

from server.app.intent import _parse_model_response, check_intent, INTENT_SYSTEM_PROMPT
from server.app.models import IntentCheckRequest
from server.tests.test_intent_read_only_routing import _FakeClient, _install_client
from server.tests.test_claude_sdk_agent import _connection

PROMPT = '只读取「综合票房」B2:B4 的三个现有数值，按 B2、B3、B4 的地址顺序列出。B2也是数据，不是表头。不修改任何单元格、公式或格式。'

def request(selected='汇总表'):
    return IntentCheckRequest.model_validate({'prompt':PROMPT,'scope':{
        'workbookName':'independent.xlsx','sourceMode':'workbook','selectionMode':'manual',
        'activeWorksheet':'汇总表','worksheetNames':['综合票房','汇总表'],'totalWorksheetCount':2,
        'sheets':[{'name':selected,'rowCount':4,'columnCount':2,'headers':['影片','票房']}]
    }})

def tool():
    return {'kind':'tool_request','planningGoal':'read_only','summary':'读取指定来源','confirmedPrompt':PROMPT,
            'request':{'id':'query','tool':'query_table','arguments':{'mode':'rows','sheets':['综合票房'],
                'range':'B2:B4','hasHeaders':False,'readSemantics':'cells','limit':3}}}

def test_normal_sdk_intent_keeps_explicit_source_instead_of_questionnaire(monkeypatch):
    client=_FakeClient([tool()]);_install_client(monkeypatch,client)
    result=asyncio.run(check_intent(request(),config=_connection()))
    assert result.kind=='tool_request'
    assert result.planningGoal=='read_only'
    assert result.sourceAuthorization.model_dump()=={'reason':'missing_source_authorization',
        'requiredSheets':['综合票房'],'missingSheets':['综合票房']}
    assert result.request.arguments.range=='B2:B4'
    from server.app.turn_state import TurnRegistry
    registry=TurnRegistry()
    registry.record_decision('scope-task',result)
    assert registry.touch('scope-task').stage=='awaiting_authorization'
    assert registry.touch('scope-task').planning_goal=='read_only'
    # This test mocks the model output. It verifies real SDK intent parsing, not native model quality.
    wire=json.dumps(client.calls,ensure_ascii=False)
    assert '这是等待选表授权，不是业务歧义' in INTENT_SYSTEM_PROMPT
    assert '17.125' not in wire

def test_already_authorized_query_has_no_wait_and_model_cannot_forge_consent():
    payload=tool();payload['sourceAuthorization']={'requiredSheets':['汇总表'],'missingSheets':['汇总表']}
    assert _parse_model_response(json.dumps(payload),request('综合票房')).sourceAuthorization is None

def test_genuinely_unclear_source_remains_clarification():
    payload={'kind':'clarification','clarification':{'id':'ambiguous','summary':'来源不明',
        'question':'需要查询哪张表？','reason':'来源未明确','scopeLabel':'',
        'fields':[{'id':'source','label':'来源工作表'}]}}
    result=_parse_model_response(json.dumps(payload),request())
    assert result.kind=='clarification'
