"""Process-loss structure receipts. Native calls only on independent test objects."""
import json
from pathlib import Path
import pytest
import server.app.worksheet_checkpoint as module
from server.app.models import WorksheetCheckpointListRequest
from server.app.worksheet_checkpoint import WorksheetCheckpointService
from server.tests.test_worksheet_checkpoint import env as checkpoint_env, request, Sheet

class PowerLoss(BaseException): pass
class NoHost:
    def __getattr__(self, key): raise AssertionError("recovery must not touch native: "+key)

def payload(host):
    identity=("wps-path:" if host=="wps-et" else "url:")+r"c:\work\example.xlsx"
    return request(host=host,workbookIdentity=identity,conversationId="conv",requestMessageId="message")

def lose_final_receipt(service,req,monkeypatch):
    write=module._write
    with monkeypatch.context() as patch:
        def crash(folder,record):
            if record["result"]["status"]=="completed":raise PowerLoss()
            write(folder,record)
        patch.setattr(module,"_write",crash)
        with pytest.raises(PowerLoss):service.execute(req,"origin")

@pytest.mark.parametrize("host",["excel","wps-et"])
def test_durable_native_receipts_finish_without_structure_or_cell_writes(checkpoint_env,monkeypatch,host):
    service,native=checkpoint_env;req=payload(host)
    lose_final_receipt(service,req,monkeypatch)
    assert native.book.calls==["Sheet2","Sheet3"]  # Each Delete exactly once. No cell setters exist in this fixture.
    disk=Path(native.book.archive).parent/"state.json"
    body=json.loads(disk.read_text(encoding="utf8"));assert body["result"]["status"]=="executing"
    assert len(body["verifiedDeletes"])==2
    fresh=WorksheetCheckpointService(NoHost())
    items=fresh.list_for_workbook(WorksheetCheckpointListRequest(workbookPath=req.workbookPath,host=host),"origin").checkpoints
    assert len(items)==1 and items[0].status=="completed"
    assert (items[0].conversationId,items[0].requestMessageId,items[0].workbookIdentity)==("conv","message",req.workbookIdentity)
    assert fresh.status(req.operationId,"origin").status=="completed"
    assert fresh.execute(req,"origin").status=="completed"  # Same ID, no reacquisition or re-delete.
    assert native.book.calls==["Sheet2","Sheet3"]

@pytest.mark.parametrize("host",["excel","wps-et"])
def test_another_pane_cannot_reissue_same_request_even_with_same_name_replacements(checkpoint_env,host):
    service,native=checkpoint_env;req=payload(host)
    assert service.execute(req,"origin").status=="completed"
    native.book.items.extend([Sheet("Sheet2",native.book),Sheet("Sheet3",native.book)])
    retry=req.model_copy(update={"operationId":"d"*32})
    with pytest.raises(ValueError,match="同一请求已有"):
        WorksheetCheckpointService(NoHost()).execute(retry,"origin")
    assert native.book.calls==["Sheet2","Sheet3"]
    assert [s.Name for s in native.book.items]==["Sheet1","Sheet2","Sheet3"]

@pytest.mark.parametrize("host",["excel","wps-et"])
@pytest.mark.parametrize("damage",["legacy","missing-action","wrong-action","archive"])
def test_insufficient_historical_ownership_never_inferred_from_missing_sheets(checkpoint_env,monkeypatch,host,damage):
    service,native=checkpoint_env;req=payload(host);lose_final_receipt(service,req,monkeypatch)
    disk=Path(native.book.archive).parent/"state.json";body=json.loads(disk.read_text(encoding="utf8"))
    if damage=="legacy":body.pop("structureRecoveryVersion")
    if damage=="missing-action":body["verifiedDeletes"].pop()
    if damage=="wrong-action":body["verifiedDeletes"][0]["sheet"]="Sheet1"
    if damage=="archive":Path(native.book.archive).write_bytes(b"broken")
    disk.write_text(json.dumps(body),encoding="utf8")
    fresh=WorksheetCheckpointService(NoHost())
    assert fresh.status(req.operationId,"origin").status=="partial_or_unknown"
    assert fresh.execute(req,"origin").status=="partial_or_unknown"
    with pytest.raises(ValueError):fresh.restore(req.operationId,"origin")
    assert native.book.calls==["Sheet2","Sheet3"]

@pytest.mark.parametrize("host",["excel","wps-et"])
def test_delete_happened_but_native_readback_receipt_did_not_commit(checkpoint_env,monkeypatch,host):
    service,native=checkpoint_env;req=payload(host);delete=Sheet.Delete
    with monkeypatch.context() as patch:
        def crash(sheet):delete(sheet);raise PowerLoss()
        patch.setattr(Sheet,"Delete",crash)
        with pytest.raises(PowerLoss):service.execute(req,"origin")
    fresh=WorksheetCheckpointService(NoHost())
    assert fresh.status(req.operationId,"origin").status=="partial_or_unknown"
    assert fresh.execute(req,"origin").status=="partial_or_unknown"
    assert native.book.calls==["Sheet2"]  # Never delete Sheet3 after restart.

@pytest.mark.parametrize("host",["excel","wps-et"])
def test_before_any_structure_call_stops_without_recreating_old_execution_rights(checkpoint_env,monkeypatch,host):
    service,native=checkpoint_env;req=payload(host);write=module._write
    with monkeypatch.context() as patch:
        def crash(folder,record):
            write(folder,record)
            if record["result"]["status"]=="prepared":raise PowerLoss()
        patch.setattr(module,"_write",crash)
        with pytest.raises(PowerLoss):service.execute(req,"origin")
    fresh=WorksheetCheckpointService(NoHost())
    assert fresh.status(req.operationId,"origin").status=="failed"
    assert fresh.execute(req,"origin").status=="failed"
    assert native.book.calls==[]

@pytest.mark.parametrize("host",["excel","wps-et"])
def test_display_attribution_cannot_name_another_workbook(checkpoint_env,host):
    service,native=checkpoint_env;req=payload(host).model_copy(update={"workbookIdentity":("wps-path:" if host=="wps-et" else "url:")+r"c:\other.xlsx"})
    with pytest.raises(ValueError):service.execute(req,"origin")
    assert native.book.calls==[]

@pytest.mark.parametrize("host",["excel","wps-et"])
@pytest.mark.parametrize("kind",["renameWorksheet","renameSheet","insertRange"])
def test_checkpoint_does_not_expand_structure_whitelist(checkpoint_env,host,kind):
    service,native=checkpoint_env
    raw=payload(host).model_dump()
    raw["plan"]["actions"]=[{"type":kind,"sheet":"Sheet2","range":"A1","shift":"down","newName":"Renamed"}]
    with pytest.raises(ValueError):service.execute(module.WorksheetDeleteCheckpointRequest.model_validate(raw),"origin")
    assert native.book.calls==[]

@pytest.mark.parametrize("host",["excel","wps-et"])
def test_discovery_contract_returns_only_persisted_attribution(checkpoint_env,monkeypatch,host):
    from fastapi import FastAPI
    from fastapi.testclient import TestClient
    from server.app.worksheet_checkpoint_api import create_worksheet_checkpoint_router
    service,native=checkpoint_env;req=payload(host);lose_final_receipt(service,req,monkeypatch)
    app=FastAPI();app.include_router(create_worksheet_checkpoint_router(["origin"],WorksheetCheckpointService(NoHost())))
    client=TestClient(app,base_url="http://127.0.0.1",client=("127.0.0.1",5000))
    response=client.post("/api/worksheet-checkpoints/list",headers={"Origin":"origin"},json={"workbookPath":req.workbookPath,"host":host})
    assert response.status_code==200,response.text
    row=response.json()["checkpoints"][0]
    assert row["status"]=="completed" and row["workbookIdentity"]==req.workbookIdentity
    assert row["conversationId"]=="conv" and row["requestMessageId"]=="message"
    assert not {"request","verifiedDeletes","sha256"}.intersection(row)
    assert native.book.calls==["Sheet2","Sheet3"]

@pytest.mark.parametrize("host",["excel","wps-et"])
@pytest.mark.parametrize("conflict",[False,True])
def test_recovered_completion_restores_whole_task_or_preserves_user_replacement(tmp_path,monkeypatch,host,conflict):
    from server.tests.test_worksheet_restore import make_book,Native,SheetModel,CellModel,request as restore_request
    monkeypatch.setenv("EXCEL_BRO_CONFIG_DIR",str(tmp_path))
    book=make_book(str(tmp_path/"structure.xlsx"));native=Native(book)
    req=restore_request(book,host=host)
    delete_calls=[];copy_calls=[];cell_setters=[]
    delete,copy,formula=SheetModel.Delete,SheetModel.Copy,CellModel.Formula
    def record_delete(sheet):delete_calls.append(sheet.Name);return delete(sheet)
    def record_copy(sheet,*args,**kwargs):copy_calls.append(sheet.Name);return copy(sheet,*args,**kwargs)
    def record_cell(cell,value):cell_setters.append(value);formula.fset(cell,value)
    monkeypatch.setattr(SheetModel,"Delete",record_delete);monkeypatch.setattr(SheetModel,"Copy",record_copy)
    monkeypatch.setattr(CellModel,"Formula",property(formula.fget,record_cell))
    lose_final_receipt(WorksheetCheckpointService(native),req,monkeypatch)
    assert delete_calls==["Sheet2","Sheet3","Sheet4"] and not cell_setters
    formula.fset(book.sheet("Sheet1").cell(1,1),"user later edit")
    if conflict:book.sheets.append(SheetModel("Sheet2",book,cells={(1,1):CellModel("user replacement")}))
    fresh=WorksheetCheckpointService(NoHost())
    assert fresh.status(req.operationId,"origin").status=="completed"
    assert delete_calls==["Sheet2","Sheet3","Sheet4"] and not copy_calls and not cell_setters
    restored=WorksheetCheckpointService(native).restore(req.operationId,"origin")
    assert restored.status==("conflict" if conflict else "completed")
    assert book.sheet("Sheet1").cell(1,1).Formula=="user later edit"
    if conflict:
        assert book.sheet("Sheet2").cell(1,1).Formula=="user replacement" and not copy_calls
    else:
        assert [s.Name for s in book.sheets]==["Sheet1","Sheet2","Sheet3","Sheet4"]
        assert book.sheet("Sheet2").cell(1,1).Formula=="1"
        assert copy_calls==["Sheet2","Sheet3","Sheet4"]
        assert WorksheetCheckpointService(NoHost()).restore(req.operationId,"origin").status=="completed"
    assert not cell_setters
