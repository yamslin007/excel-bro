"""Integration-test bridge/registry/compiler fixture. No workbook or service."""
import asyncio
import json
import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
sys.stdin.reconfigure(encoding="utf-8")
sys.stdout.reconfigure(encoding="utf-8")
from server.app.models import DataToolResult, PlanRequest
from server.app.task_bridge import BridgeBinding, TaskToolBridge, arguments_fingerprint
from server.app.local_results import local_results
from server.app.result_plan import compile_result_plan

payload = json.load(sys.stdin)
args = payload["arguments"]
if payload.get("mode") == "call":
    print(json.dumps({"operationId":"op_"+"c"*32,"tool":"query_table","arguments":args,
        "requestFingerprint":arguments_fingerprint("query_table",args),"expiresAt":0}))
else:
    async def compile_query():
        binding = BridgeBinding(task_id=payload.get("taskId","task-1"),host_id=payload["hostId"],workbook_name="query.xlsx",
            workbook_identity=payload["identity"],source_fingerprint=payload["sourceFingerprint"],authorized_key="a"*64)
        bridge = TaskToolBridge().open(binding)
        import server.app.task_bridge as module
        module.secrets.token_hex = lambda n: "c"*(2*n)
        task = asyncio.create_task(bridge.request("query_table",args))
        await asyncio.sleep(0)
        call=bridge.pending_calls[0]
        bridge.deliver(operation_id=call["operationId"],request_fingerprint=call["requestFingerprint"],host_id=binding.host_id,
            workbook_name=binding.workbook_name,workbook_identity=binding.identity,source_fingerprint=binding.source_fingerprint,
            result=DataToolResult.model_validate(payload["result"]),error_code=None)
        receipt=await task
        if receipt.get("status")!="ok": raise ValueError(receipt)
        item=local_results.resolve(binding.task_id,receipt["resultRef"])
        request=PlanRequest.model_validate({"prompt":"query fixture","hostId":binding.host_id,"workbook":{
            "name":binding.workbook_name,"workbookIdentity":binding.identity,"sourceFingerprint":binding.source_fingerprint,
            "capturedAt":"2026-11-06T00:00:00Z","activeWorksheet":"Source",
            "worksheets":[{"name":n,"usedRange":"A1:C5","rowCount":5,"columnCount":3,"headers":[]} for n in payload.get("sheets",["Source","Target"])]}})
        plan=compile_result_plan(item,request,target_sheet=payload.get("targetSheet","Target"),
            target_range=payload.get("targetRange","A1:B3"),include_header=False,
            write_layout=payload.get("writeLayout","range"))
        print(plan.model_dump_json(exclude_none=True))
    asyncio.run(compile_query())
