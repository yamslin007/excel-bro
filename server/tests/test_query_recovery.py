import asyncio
from copy import deepcopy
import pytest
from server.app.calculated_evidence import input_fingerprint
from server.app.local_results import local_results
from server.app.models import DataToolResult,CalculatedResultEvidence
from server.app.task_bridge import TaskToolBridge,BridgeBinding
from server.app.result_plan import compile_result_plan
from server.tests.test_prepare_python_data_bridge import _plan_request

@pytest.mark.parametrize("host",["excel-office","wps-et"])
@pytest.mark.parametrize("kind",["used","fixed"])
@pytest.mark.parametrize("fault",["none","missing","query","identity","result","truncated"])
def test_actual_query_receipt_registration_and_compiler(host,kind,fault):
 local_results.reset()
 identity="url:https://example.com/数据.xlsx" if host=="excel-office" else "wps-path:c:\\query.xlsx"
 args={"mode":"aggregate","sheets":["Sheet1"],"hasHeaders":True,"filters":[{"field":"状态","operator":"equals","value":"已完成"}],
       "groupBy":["组"],"metrics":[{"operation":"sum","field":"金额","outputName":"合计"}],**({"range":"A1:C5"} if kind=="fixed" else {})}
 async def run():
  binding=BridgeBinding(task_id="turn-py-data",host_id=host,workbook_name="数据.xlsx",workbook_identity=identity,source_fingerprint="fp-source-1",authorized_key="a"*64)
  bridge=TaskToolBridge().open(binding);task=asyncio.create_task(bridge.request("query_table",args));await asyncio.sleep(0)
  call=bridge.pending_calls[0]
  rows=[["甲",5],["乙",10],["丙",15]];headers=["组","合计"]
  evidence={"version":1,"queryReceipt":{"version":1,"operationId":call["operationId"],"requestFingerprint":call["requestFingerprint"],"resultFingerprint":input_fingerprint([headers,*rows])},
    "sources":[{"sheetName":"Sheet1","range":"A1:C5","valueFingerprint":input_fingerprint([["组","状态","金额"],["甲","已完成",5],["乙","已完成",10],["丙","已完成",15],["甲","待处理",99]]),
      "readKind":"range" if kind=="fixed" else "worksheet-used-range","readEvidence":{"kind":"fixed-range" if kind=="fixed" else "worksheet-used-range","complete":True,"workbookIdentity":identity,"sheetIdentity":"stable","range":"A1:C5"}}]}
  result={"requestId":call["operationId"],"tool":"query_table","title":"sum","headers":headers,"rows":rows,"sourceSheets":["Sheet1"],"scannedRows":4,"complete":True,"calculation":"sum","warnings":[],"queryRecoveryEvidence":deepcopy(evidence)}
  if fault=="missing":result.pop("queryRecoveryEvidence")
  if fault=="query":result["queryRecoveryEvidence"]["queryReceipt"]["requestFingerprint"]="f"*64
  if fault=="identity":result["queryRecoveryEvidence"]["sources"][0]["readEvidence"]["workbookIdentity"]="url:other"
  if fault=="result":result["rows"][0][1]=99
  if fault=="truncated":result.update(truncated=True,truncation={"shownRows":3,"totalRows":4,"limit":3})
  bridge.deliver(operation_id=call["operationId"],request_fingerprint=call["requestFingerprint"],host_id=host,workbook_name=binding.workbook_name,
      workbook_identity=identity,source_fingerprint=binding.source_fingerprint,result=DataToolResult.model_validate(result),error_code=None)
  receipt=await task
  if fault not in ("none","missing"):
   assert receipt["status"]=="error";return
  item=local_results.resolve(binding.task_id,receipt["resultRef"])
  request=_plan_request(hostId=host);request.workbook.worksheets.append(request.workbook.worksheets[0].model_copy(update={"name":"Target"}))
  plan=compile_result_plan(item,request,target_sheet="Target",target_range="A1:B3",include_header=False)
  if fault=="missing":assert plan.calculatedResultEvidence is None;return
  assert len(plan.actions)==3
  assert plan.calculatedResultEvidence.version==3
  assert plan.calculatedResultEvidence.queryReceipt.requestFingerprint==call["requestFingerprint"]
  assert plan.calculatedResultEvidence.sources[0].readEvidence.range=="A1:C5"
  malformed=plan.calculatedResultEvidence.model_dump(exclude_none=True);malformed["sources"][0].pop("readEvidence")
  with pytest.raises(ValueError):CalculatedResultEvidence.model_validate(malformed)
 asyncio.run(run())
