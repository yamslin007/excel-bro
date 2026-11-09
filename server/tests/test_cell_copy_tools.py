import asyncio
from copy import deepcopy
import json
import pytest
from server.app.agent_tools import local_query_tool_definitions, local_terminal_tool_definitions, project_query_receipt
from server.app.calculated_evidence import input_fingerprint
from server.app.models import DataToolResult, QueryTableArguments
from server.app.local_results import local_results
from server.app.result_plan import compile_result_plan, ResultPlanError
from server.app.task_bridge import TaskToolBridge, BridgeBinding
from server.tests.test_prepare_python_data_bridge import _plan_request
from server.tests.test_claude_sdk_agent import _FakeSdk, _install_fake, _connection, _plan_request as sdk_request
from server.app import claude_sdk_agent

VALUES=[[17.125],[-28.75],[309.5]]
ARGS={"mode":"rows","readSemantics":"cells","range":"B2:B4","sheets":["Sheet1"],"hasHeaders":False,"limit":3}

async def registered(host="excel-office",fault=None):
    local_results.reset()
    identity="url:https://example.com/copy.xlsx" if host=="excel-office" else "wps-path:c:\\copy.xlsx"
    binding=BridgeBinding(task_id="turn-py-data",host_id=host,workbook_name="copy.xlsx",workbook_identity=identity,source_fingerprint="fp-source-1",authorized_key="a"*64)
    bridge=TaskToolBridge().open(binding)
    task=asyncio.create_task(bridge.request("query_table",ARGS));await asyncio.sleep(0)
    call=bridge.pending_calls[0]
    result={"requestId":call["operationId"],"tool":"query_table","title":"raw cells","headers":["列1"],"rows":deepcopy(VALUES),"sourceSheets":["Sheet1"],"scannedRows":3,"complete":True,"calculation":"address order","warnings":[],
      "queryRecoveryEvidence":{"version":1,"queryReceipt":{"version":1,"operationId":call["operationId"],"requestFingerprint":call["requestFingerprint"],"resultFingerprint":input_fingerprint([["列1"],*VALUES])},
        "sources":[{"sheetName":"Sheet1","range":"B2:B4","valueFingerprint":input_fingerprint(VALUES),"readKind":"range","readEvidence":{"kind":"fixed-range","complete":True,"workbookIdentity":identity,"sheetIdentity":"stable-source","range":"B2:B4"}}]}}
    if fault=="missing":result.pop("queryRecoveryEvidence")
    if fault=="skip-first":result["rows"]=result["rows"][1:]
    if fault=="extra-column":result["rows"]=[["Sheet1",*r] for r in result["rows"]];result["headers"]=["工作表","列1"]
    if fault=="changed":result["rows"][1]=[999.75]
    if fault in ("skip-first","extra-column","changed"):
        result["queryRecoveryEvidence"]["queryReceipt"]["resultFingerprint"]=input_fingerprint([result["headers"],*result["rows"]])
    bridge.deliver(operation_id=call["operationId"],request_fingerprint=call["requestFingerprint"],host_id=host,workbook_name="copy.xlsx",workbook_identity=identity,source_fingerprint="fp-source-1",result=DataToolResult.model_validate(result),error_code=None)
    receipt=await task
    if fault not in (None,"missing"):
        assert receipt["status"]=="error";return None,None
    assert receipt["status"]=="ok"
    projected=json.dumps(project_query_receipt(receipt),ensure_ascii=False)
    assert all(str(v[0]) not in projected for v in VALUES)
    item=local_results.resolve("turn-py-data",receipt["resultRef"])
    request=_plan_request(hostId=host)
    request.workbook.worksheets.append(request.workbook.worksheets[0].model_copy(update={"name":"Target"}))
    return item,request

@pytest.mark.parametrize("host",["excel-office","wps-et"])
def test_actual_owned_ref_compiles_first_row_and_three_single_cells(host):
    item,request=asyncio.run(registered(host))
    plan=compile_result_plan(item,request,target_sheet="Target",target_range="B2:B4",write_layout="cells")
    assert [(a.type,a.sheet,a.range,a.values) for a in plan.actions]==[("writeValues","Target",f"B{r}",v and [v]) for r,v in zip((2,3,4),VALUES)]
    assert plan.localResultRef==item.handle
    assert plan.calculatedResultEvidence.sources[0].range=="B2:B4"
    assert plan.calculatedResultEvidence.version==3
    with pytest.raises(ResultPlanError,match="表头"):
        compile_result_plan(item,request,target_sheet="Target",target_range="B2:B4",write_layout="cells",include_header=True)

@pytest.mark.parametrize("fault",["skip-first","extra-column","changed"])
def test_changed_address_matrix_cannot_sign_a_valid_copy(fault):
    asyncio.run(registered(fault=fault))

def test_missing_read_evidence_cannot_enable_new_cells_layout():
    item,request=asyncio.run(registered(fault="missing"))
    with pytest.raises(ResultPlanError,match="完整读取收据"):
        compile_result_plan(item,request,target_sheet="Target",target_range="B2:B4",write_layout="cells")

@pytest.mark.parametrize("change",[{"hasHeaders":True},{"sortBy":"列1"},{"range":None},{"fields":["列1"]},{"filters":[{"field":"列1","operator":"equals","value":1}]}])
def test_cells_contract_rejects_table_transformations(change):
    with pytest.raises(ValueError):QueryTableArguments.model_validate({**ARGS,**change})

def test_registered_model_tools_express_address_read_and_single_cell_layout():
    query=next(t["function"] for t in local_query_tool_definitions() if t["function"]["name"]=="query_table")
    submit=next(t["function"] for t in local_terminal_tool_definitions() if t["function"]["name"]=="submit_result_plan")
    assert "readSemantics" in query["parameters"]["properties"]
    assert submit["parameters"]["properties"]["writeLayout"]["enum"]==["range","cells"]

def test_source_values_are_not_accepted_as_a_user_decision(monkeypatch,tmp_path):
    fake=_FakeSdk(invoke=("submit_clarification",{"clarification":{"decisionKind":"source_values","id":"raw","summary":"values","question":"fill values","reason":"no values in prompt","scopeLabel":"selected","fields":[{"id":"v","label":"source value"}]}}))
    _install_fake(monkeypatch,tmp_path,fake)
    with pytest.raises(claude_sdk_agent.LLMResponseError):asyncio.run(claude_sdk_agent.run_sdk_plan(sdk_request(),_connection()))
    assert fake.tool_result["is_error"] is True
    assert "SOURCE_VALUES_REQUIRE_LOCAL_READ" in json.dumps(fake.tool_result)

@pytest.mark.parametrize("kind",["missing_target","ambiguous_mapping","business_decision"])
def test_genuine_user_decisions_still_clarify(monkeypatch,tmp_path,kind):
    fake=_FakeSdk(invoke=("submit_clarification",{"clarification":{"decisionKind":kind,"id":"decision","summary":"decision","question":"which target/mapping?","reason":"ambiguous user instruction","scopeLabel":"selected","fields":[{"id":"target","label":"target"}]}}))
    _install_fake(monkeypatch,tmp_path,fake)
    assert asyncio.run(claude_sdk_agent.run_sdk_plan(sdk_request(),_connection())).kind=="clarification"

@pytest.mark.parametrize("host",["excel-office","wps-et"])
def test_equal_values_keep_actual_address_mapping(monkeypatch,host):
    monkeypatch.setattr(__import__(__name__,fromlist=["VALUES"]),"VALUES",[[7.25],[7.25],[7.25]])
    item,request=asyncio.run(registered(host))
    plan=compile_result_plan(item,request,target_sheet="Target",target_range="B2:B4",write_layout="cells")
    intent=plan.calculatedResultEvidence.cellCopy
    assert intent is not None
    assert intent.taskId==item.task_id
    assert intent.sourceSheetId=="stable-source"
    assert [(m.source,m.target,m.actionIndex) for m in intent.mappings]==[("B2","B2",0),("B3","B3",1),("B4","B4",2)]
    assert [a.values for a in plan.actions]==[[[7.25]],[[7.25]],[[7.25]]]
