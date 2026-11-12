"""Host-only pending target metadata survives the persisted plan without model authority."""
import pytest
from pydantic import ValidationError
from server.app.models import OfficeExecutionRegisterRequest
from server.app.excel_agent import _normalize_submitted_plan, _plan_tool_schema

def registration():
    return dict(operationId='pending-target-op', workbookIdentity='url:book',authorizedSheetNames=['T'],confirmed=True,
        plan=dict(id='plan',title='test',summary='test',actions=[dict(type='writeFormulas',sheet='T',range='B2',formulas=[['=2']])],
          targetWorksheetEvidence=dict(version=1,host='excel',workbookIdentity='url:book',targets=[dict(name='T',id='id')]),
          pendingTargetEvidence=dict(version=1,executionId='pending-target-op',planId='plan',workbookIdentity='url:book',
             targets=[dict(actionIndex=0,type='writeFormulas',sheet='T',sheetId='id',range='B2',actionFingerprint='calc:v1:12345678',prefixes=['calc:v1:12345678'])])))

@pytest.mark.parametrize('field,value', [('executionId','other'),('planId','other'),('workbookIdentity','url:other')])
def test_reject_misbinding(field,value):
    r=registration();r['plan']['pendingTargetEvidence'][field]=value
    with pytest.raises(ValidationError,match='执行身份'):OfficeExecutionRegisterRequest.model_validate(r)

@pytest.mark.parametrize('field,value',[('sheetId','replacement'),('range','B3'),('actionIndex',1)])
def test_reject_target_misbinding(field,value):
    r=registration();r['plan']['pendingTargetEvidence']['targets'][0][field]=value
    with pytest.raises(ValidationError):OfficeExecutionRegisterRequest.model_validate(r)

def test_contract_roundtrip_and_model_refusal():
    r=registration();validated=OfficeExecutionRegisterRequest.model_validate(r)
    assert OfficeExecutionRegisterRequest.model_validate_json(validated.model_dump_json()).plan.pendingTargetEvidence==validated.plan.pendingTargetEvidence
    with pytest.raises(ValueError,match='宿主'): _normalize_submitted_plan(r['plan'])
    assert 'pendingTargetEvidence' not in str(_plan_tool_schema())

def test_ledger_preserves_original_baseline_across_receipt(tmp_path):
    from server.app.task_ledger import FolderOperationLedger
    # API/ledger uses the entire trusted plan JSON. No reopen-time baseline replacement.
    ledger=FolderOperationLedger(lambda:tmp_path/'state.sqlite3')
    r=OfficeExecutionRegisterRequest.model_validate(registration())
    rec,_=ledger.register_office_execution(r.operationId,'fingerprint',plan=r.plan.model_dump(mode='json'),
       authorization={'authorizedSheetNames':['T'],'allowedExternalFiles':[]},workbook_identity=r.workbookIdentity)
    assert ledger.office_execution(r.operationId).plan['pendingTargetEvidence']==r.plan.pendingTargetEvidence.model_dump()
