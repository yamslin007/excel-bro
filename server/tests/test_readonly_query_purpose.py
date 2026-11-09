import asyncio
import json
import pytest
from server.app.task_bridge import BridgeBinding, TaskToolBridge
from server.app.local_results import local_results
from server.app.models import DataToolResult, BridgePendingCall, QueryTableArguments
from server.app.result_plan import compile_result_plan, ResultPlanError
from server.tests.test_prepare_python_data_bridge import _plan_request

ARGS={"mode":"rows","readSemantics":"cells","range":"B2:B4","sheets":["Sheet1"],"hasHeaders":False,"limit":3}
VALUES=[[17.125],[-28.75],[309.5]]

@pytest.mark.parametrize("host",["excel-office","wps-et"])
def test_registered_task_purpose_reaches_actual_poll_and_readonly_reference_cannot_write(host):
    async def run():
        local_results.reset()
        request=_plan_request(hostId=host).model_copy(update={"planningGoal":"read_only"})
        binding=BridgeBinding.from_request(request,task_id="readonly-regression")
        bridge=TaskToolBridge().open(binding)
        pending=asyncio.create_task(bridge.request("query_table",ARGS))
        await asyncio.sleep(0)
        call=BridgePendingCall.model_validate(bridge.pending_calls[0])
        assert call.planningGoal=="read_only"
        assert "planningGoal" not in call.arguments
        result=DataToolResult(requestId=call.operationId,tool="query_table",title="Address values",headers=["列1"],rows=VALUES,
            sourceSheets=["Sheet1"],scannedRows=3,complete=True,calculation="address order",warnings=[])
        bridge.deliver(operation_id=call.operationId,request_fingerprint=call.requestFingerprint,host_id=host,
            workbook_name=binding.workbook_name,workbook_identity=binding.identity,source_fingerprint=binding.source_fingerprint,
            result=result,error_code=None)
        receipt=await pending
        assert receipt["status"]=="ok"
        assert all(str(row[0]) not in json.dumps(receipt) for row in VALUES)
        item=local_results.resolve(binding.task_id,receipt["resultRef"])
        assert item.rows==VALUES and item.planning_goal=="read_only"
        assert item.query_receipt is None and item.calculation_sources is None and not item.address_preserving
        for layout in ("range","cells"):
            with pytest.raises(ResultPlanError) as error:
                compile_result_plan(item,request,target_sheet="Sheet1",target_range="B2:B4",write_layout=layout,include_header=False)
            assert error.value.code=="readonly_result"
        # An explicit subsequent write task must reacquire a result; an old ref never changes purpose.
        write_request=request.model_copy(update={"planningGoal":"write_preview"})
        TaskToolBridge().open(BridgeBinding.from_request(write_request,task_id=binding.task_id))
        assert local_results.resolve(binding.task_id,receipt["resultRef"]) is None
    asyncio.run(run())

def test_model_cannot_select_purpose_in_query_arguments():
    parsed=QueryTableArguments.model_validate({**ARGS,"planningGoal":"read_only"})
    assert "planningGoal" not in parsed.model_dump()  # not part of the model-facing schema
    request=_plan_request().model_copy(update={"planningGoal":"write_preview"})
    assert BridgeBinding.from_request(request,task_id="write").planning_goal=="write_preview"

def test_readonly_result_registration_rejects_forged_recovery_sources():
    local_results.reset()
    binding=BridgeBinding.from_request(_plan_request().model_copy(update={"planningGoal":"read_only"}),task_id="readonly-forged")
    TaskToolBridge().open(binding)
    result=DataToolResult(requestId="q",tool="query_table",title="q",headers=["v"],rows=[[1]],sourceSheets=["Sheet1"],scannedRows=1,complete=True,calculation="q",warnings=[])
    with pytest.raises(ValueError):local_results.register(binding.task_id,result,None,calculation_sources=[{"sheet":"Sheet1"}])
