from concurrent.futures import ThreadPoolExecutor
import asyncio
from copy import deepcopy
import pytest
from server.app.task_ledger import FolderOperationLedger
from server.app.result_plan import compile_result_plan
from server.tests.test_cell_copy_tools import registered


def setup_copy(tmp_path,host="excel-office"):
    item,request=asyncio.run(registered(host))
    plan=compile_result_plan(item,request,target_sheet="Target",target_range="B2:B4",write_layout="cells").model_dump(mode="json",exclude_none=True)
    plan["targetWorksheetEvidence"]={"version":1,"host":"wps" if host=="wps-et" else "excel","workbookIdentity":plan["calculatedResultEvidence"]["cellCopy"]["workbookIdentity"],"targets":[{"name":"Target","id":"stable-target"}]}
    database=tmp_path/"isolated.sqlite3"
    ledger=FolderOperationLedger(lambda:database)
    identity=plan["calculatedResultEvidence"]["cellCopy"]["workbookIdentity"]
    auth={"authorizedSheetNames":["Sheet1","Target"],"allowedExternalFiles":[],"taskOrigin":{"conversationId":"original-chat","messageId":"original-plan-message"}}
    parent,_=ledger.register_office_execution("parent-copy","parent-fp",plan=plan,authorization=auth,workbook_identity=identity,task_id=item.task_id,identity_prefix="wps-path:" if host=="wps-et" else "url:")
    parent=ledger.begin_office_action(parent.operation_id,expected_revision=parent.revision,owner_token=parent.owner_token,action_index=0,before_snapshot={"before":"first"})
    parent=ledger.complete_office_action(parent.operation_id,expected_revision=parent.revision,owner_token=parent.owner_token,action_index=0,checkpoint={"ranges":[{"actionIndex":0}]})
    parent=ledger.begin_office_action(parent.operation_id,expected_revision=parent.revision,owner_token=parent.owner_token,action_index=1,before_snapshot={"before":"second"})
    parent=ledger.suspend_office_execution(parent.operation_id,expected_revision=parent.revision,owner_token=parent.owner_token,error={"code":"interrupted"})
    args=dict(expected_revision=parent.revision,successor_id="latest-copy",request_fingerprint="latest-fp",plan=plan,authorization=auth,workbook_identity=identity)
    return ledger,parent,args

@pytest.mark.parametrize("host",["excel-office","wps-et"])
def test_atomic_handoff_retains_parent_facts_and_retries_one_successor(tmp_path,host):
    ledger,parent,args=setup_copy(tmp_path,host)
    def submit(i):
        return ledger.handoff_cell_copy(parent.operation_id,**{**args,"successor_id":f"latest-copy-{i}"})
    with ThreadPoolExecutor(max_workers=2) as pool:
        results=list(pool.map(submit,[1,2]))
    assert sum(created for _,created in results)==1
    assert len({record.operation_id for record,_ in results})==1
    updated=ledger.office_execution(parent.operation_id)
    assert updated.successor_operation_id==results[0][0].operation_id
    assert results[0][0].parent_operation_id==parent.operation_id
    assert results[0][0].task_id==parent.task_id
    assert results[0][0].authorization["taskOrigin"]==parent.authorization["taskOrigin"]
    assert (updated.next_action_index,updated.in_flight_action_index,updated.before_snapshot,updated.checkpoint)==(parent.next_action_index,parent.in_flight_action_index,parent.before_snapshot,parent.checkpoint)
    # A lost response plus a fresh ledger instance still finds the committed link.
    fresh=FolderOperationLedger(ledger._path)
    retry,created=fresh.handoff_cell_copy(parent.operation_id,**args)
    assert not created and retry.operation_id==updated.successor_operation_id
    with pytest.raises(RuntimeError,match="后续执行"):
        ledger.claim_office_resume(parent.operation_id,expected_revision=updated.revision)
    with pytest.raises(RuntimeError,match="后续执行"):
        ledger.reconcile_office_action(parent.operation_id,expected_revision=updated.revision,action_index=1,outcome="not_applied")

@pytest.mark.parametrize("fault",["missing-map","changed-map","authorization","identity","revision"])
def test_invalid_handoff_is_atomic_and_retains_original(tmp_path,fault):
    ledger,parent,args=setup_copy(tmp_path)
    args=deepcopy(args)
    if fault=="missing-map": del args["plan"]["calculatedResultEvidence"]["cellCopy"]
    if fault=="changed-map": args["plan"]["calculatedResultEvidence"]["cellCopy"]["mappings"][0]["source"]="B3"
    if fault=="authorization": args["authorization"]["authorizedSheetNames"]=["Target"]
    if fault=="identity": args["workbook_identity"]="url:other.xlsx"
    if fault=="revision": args["expected_revision"]-=1
    with pytest.raises(RuntimeError): ledger.handoff_cell_copy(parent.operation_id,**args)
    assert ledger.office_execution(parent.operation_id)==parent
    assert ledger.office_execution("latest-copy") is None


def test_restore_claim_fences_handoff_and_does_not_advance_forward_cursor(tmp_path):
    ledger,parent,args=setup_copy(tmp_path)
    claimed=ledger.claim_copy_restore(parent.operation_id,parent.revision)
    assert claimed.next_action_index==1 and claimed.in_flight_action_index==1
    assert claimed.checkpoint==parent.checkpoint and claimed.before_snapshot==parent.before_snapshot
    with pytest.raises(RuntimeError): ledger.claim_copy_restore(parent.operation_id,claimed.revision)
    with pytest.raises(RuntimeError): ledger.handoff_cell_copy(parent.operation_id,**{**args,"expected_revision":claimed.revision})
    with pytest.raises(RuntimeError): ledger.claim_office_resume(parent.operation_id,expected_revision=claimed.revision)


def test_zero_write_completion_keeps_audit_and_skips_all_host_actions(tmp_path):
    ledger,parent,args=setup_copy(tmp_path)
    child,_=ledger.handoff_cell_copy(parent.operation_id,**args,no_write=True)
    assert child.status=="completed" and child.next_action_index==0
    assert child.result=={"noWrite":True,"reason":"all_targets_current"}
    assert ledger.office_execution(parent.operation_id).next_action_index==1


@pytest.mark.parametrize("no_write",[False,True])
def test_office_handoff_http_and_lost_response_retry(tmp_path,monkeypatch,no_write):
    from fastapi.testclient import TestClient
    import server.app.main as main
    ledger,parent,args=setup_copy(tmp_path)
    monkeypatch.setattr(main,"_folder_operation_ledger",ledger)
    request={"expectedRevision":parent.revision,"noWrite":no_write,"registration":{"operationId":"child-http","plan":args["plan"],
        "authorizedSheetNames":args["authorization"]["authorizedSheetNames"],"allowedExternalFiles":[],
        "workbookIdentity":args["workbook_identity"],"taskId":parent.task_id,"confirmed":True}}
    client=TestClient(main.app)
    first=client.post(f"/api/office/executions/{parent.operation_id}/continue-copy",json=request)
    assert first.status_code==200,first.text
    assert bool(first.json()["ownerToken"]) is not no_write
    assert first.json()["taskId"]==parent.task_id
    assert first.json()["taskOrigin"]==parent.authorization["taskOrigin"]
    request["registration"]["operationId"]="retry-http"
    retry=client.post(f"/api/office/executions/{parent.operation_id}/continue-copy",json=request)
    assert retry.status_code==200,retry.text
    assert retry.json()["operationId"]==first.json()["operationId"] and retry.json()["ownerToken"] is None
    assert ledger.office_execution("retry-http") is None


@pytest.mark.parametrize("no_write",[False,True])
def test_wps_atomic_material_http_survives_lost_response_and_restart(tmp_path,monkeypatch,no_write):
    from fastapi.testclient import TestClient
    import server.app.main as main
    from server.app.models import WpsRecoveryDescriptor
    from server.app.models import recovery_package_plan_fingerprint
    from datetime import datetime,timezone
    import json
    ledger,parent,args=setup_copy(tmp_path,"wps-et")
    # Contract fixture: three raw address mappings come from the actual query/compiler above.
    evidence=args["plan"]["calculatedResultEvidence"]
    descriptor={"targetWorksheetEvidence":args["plan"]["targetWorksheetEvidence"],"resumeContext":{"version":4,"hostVersion":"12.1","sources":[],"calculatedResultEvidence":evidence},
      "actions":[{"actionIndex":i,"type":"writeValues","sheet":a["sheet"],"range":a["range"],"rowCount":1,"columnCount":1,"cellCount":1,"previewFingerprint":"v2:1:aaaaaaaa","expectedFingerprint":"v2:1:bbbbbbbb"} for i,a in enumerate(args["plan"]["actions"])]}
    # The parent's WPS descriptor has the same immutable intent as its real compiled plan.
    with ledger._connect() as connection:
        connection.execute("UPDATE office_executions SET plan_json=?,authorization_json=?,before_snapshot_json=?,checkpoint_json=?,error_json=NULL WHERE operation_id=?",(
            json.dumps(descriptor),json.dumps(args["authorization"]),
            json.dumps({"sheetName":"Target","range":"B3","type":"writeValues","beforeFingerprint":"v2:1:aaaaaaaa"}),
            json.dumps({"sheetName":"Target","range":"B2","type":"writeValues","beforeFingerprint":"v2:1:aaaaaaaa","afterFingerprint":"v2:1:bbbbbbbb"}),parent.operation_id))
    package={"schemaVersion":1,"host":"wps","operationId":"wps-child-http","taskId":parent.task_id,"workbookIdentity":args["workbook_identity"],
      "authorizedSheetNames":args["authorization"]["authorizedSheetNames"],"targetWorksheetEvidence":descriptor["targetWorksheetEvidence"],"planId":"latest-test","planTitle":"latest copy",
      "planFingerprint":recovery_package_plan_fingerprint(descriptor["actions"]),"hostVersion":"12.1","createdAt":datetime.now(timezone.utc).isoformat(),
      "sourceEvidence":descriptor["resumeContext"],"actions":[{**d,"values":a["values"],"beforeValues":[[-1]],"beforeFormulas":[[-1]]} for d,a in zip(descriptor["actions"],args["plan"]["actions"])]}
    monkeypatch.setattr(main,"_folder_operation_ledger",ledger)
    request={"expectedRevision":parent.revision,"noWrite":no_write,"recoveryPackageJson":json.dumps(package),"registration":{"operationId":"wps-child-http","descriptor":descriptor,"taskId":parent.task_id,"authorizedSheetNames":package["authorizedSheetNames"],"workbookIdentity":args["workbook_identity"],"confirmed":True}}
    client=TestClient(main.app)
    first=client.post(f"/api/wps/executions/{parent.operation_id}/continue-copy",json=request)
    assert first.status_code==200,first.text
    assert bool(first.json()["ownerToken"]) is not no_write
    monkeypatch.setattr(main,"_folder_operation_ledger",FolderOperationLedger(ledger._path))
    loaded=client.get("/api/execution-recovery/wps-child-http")
    assert loaded.status_code==200,loaded.text
    assert loaded.json()["packageJson"]==request["recoveryPackageJson"]
    retry=client.post(f"/api/wps/executions/{parent.operation_id}/continue-copy",json=request)
    assert retry.status_code==200 and retry.json()["ownerToken"] is None
    assert ledger.office_execution(parent.operation_id).next_action_index==1


def test_successor_cannot_be_reclaimed_using_another_panes_fresh_revision(tmp_path):
    ledger,parent,args=setup_copy(tmp_path)
    child,_=ledger.handoff_cell_copy(parent.operation_id,**args)
    child=ledger.suspend_office_execution(child.operation_id,expected_revision=child.revision,owner_token=child.owner_token,error={"code":"ready"})
    first=ledger.claim_office_resume(child.operation_id,expected_revision=child.revision)
    with pytest.raises(RuntimeError,match="另一个窗格"):
        ledger.claim_office_resume(first.operation_id,expected_revision=first.revision)
    assert ledger.office_execution(first.operation_id).owner_token==first.owner_token


def test_embedded_package_retirement_requires_successful_restore(tmp_path):
    import hashlib
    ledger,parent,args=setup_copy(tmp_path,"wps-et")
    child,_=ledger.handoff_cell_copy(parent.operation_id,**args,package_json="private-package",package_expiry="2099-01-01T00:00:00Z")
    with pytest.raises(RuntimeError,match="尚未核验恢复"):
        ledger.remove_continuation_package(child.operation_id)
    assert ledger.continuation_package(child.operation_id) is not None
    ledger.record_office_disposition(child.operation_id,"undone")
    assert ledger.remove_continuation_package(child.operation_id)
    assert ledger.continuation_package(child.operation_id) is None
    assert not ledger.remove_continuation_package(child.operation_id)
    record=ledger.recovery_package_retirement(child.operation_id)
    assert record["digest"]==hashlib.sha256(b"private-package").hexdigest()
    assert record["removedAt"] is not None


@pytest.mark.parametrize("host", ["office", "wps"])
def test_restore_claim_http_requires_confirmation_and_fences_retries(tmp_path, monkeypatch, host):
    """Exercise the exact request accepted by both normal-panel API clients, not a mocked claim."""
    import json
    from fastapi.testclient import TestClient
    import server.app.main as main
    ledger, parent, args = setup_copy(tmp_path, "wps-et" if host == "wps" else "excel-office")
    if host == "wps":
        descriptor = {"targetWorksheetEvidence": args["plan"]["targetWorksheetEvidence"],
          "resumeContext": {"version": 4, "hostVersion": "12.1", "sources": [],
                            "calculatedResultEvidence": args["plan"]["calculatedResultEvidence"]},
          "actions": [{"actionIndex": i, "type": "writeValues", "sheet": a["sheet"], "range": a["range"],
                       "rowCount": 1, "columnCount": 1, "cellCount": 1,
                       "previewFingerprint": "v2:1:aaaaaaaa", "expectedFingerprint": "v2:1:bbbbbbbb"}
                      for i, a in enumerate(args["plan"]["actions"])]}
        with ledger._connect() as connection:
            connection.execute("UPDATE office_executions SET plan_json=?, before_snapshot_json=NULL, checkpoint_json=NULL WHERE operation_id=?",
                               (json.dumps(descriptor), parent.operation_id))
        parent = ledger.office_execution(parent.operation_id)
    monkeypatch.setattr(main, "_folder_operation_ledger", ledger)
    client = TestClient(main.app)
    route = f"/api/{host}/executions/{parent.operation_id}/restore-copy"
    for body in ({"expectedRevision": parent.revision},
                 {"expectedRevision": parent.revision, "confirmed": False}):
        response = client.post(route, json=body)
        assert response.status_code == 422
        assert ledger.office_execution(parent.operation_id) == parent
    stale = client.post(route, json={"expectedRevision": parent.revision - 1, "confirmed": True})
    assert stale.status_code == 409
    assert ledger.office_execution(parent.operation_id) == parent
    claimed = client.post(route, json={"expectedRevision": parent.revision, "confirmed": True})
    assert claimed.status_code == 200, claimed.text
    after = ledger.office_execution(parent.operation_id)
    assert after.revision == parent.revision + 1
    assert after.error["code"] == "COPY_RESTORE_CLAIMED"
    assert (after.next_action_index, after.in_flight_action_index, after.before_snapshot, after.checkpoint) == (
        parent.next_action_index, parent.in_flight_action_index, parent.before_snapshot, parent.checkpoint)
    assert after.undone_at is None and after.abandoned_at is None
    duplicate = client.post(route, json={"expectedRevision": after.revision, "confirmed": True})
    assert duplicate.status_code == 409
    assert ledger.office_execution(parent.operation_id) == after
