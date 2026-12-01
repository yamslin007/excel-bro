from types import SimpleNamespace as NS
import threading
import pytest
from server.app.models import AnalysisPlan
from server.app.wps_native_session import BoundLiteralSession, NativeSessionError
from server.app.wps_native_session_api import WpsNativeSessionCommand
from server.app.calculated_evidence import input_fingerprint

class Collection:
    def __init__(self,*items):self.items=list(items)
    @property
    def Count(self):return len(self.items)
    def Item(self,i):return self.items[i-1]

class Cell:
    def __init__(self,parent,value=None):
        self.Parent=parent;self.value=value;self.formula=value if value is not None else ''
        self.MergeCells=False;self.writes=0;self.hook=None
    @property
    def Value2(self):return self.value
    @Value2.setter
    def Value2(self,value):
        if self.hook:self.hook()
        self.writes+=1;self.value=value;self.formula=value
    @property
    def Formula(self):return self.formula
    @property
    def HasFormula(self):return isinstance(self.formula,str) and self.formula.startswith('=')
    @Formula.setter
    def Formula(self,value):self.writes+=1;self.formula=value
    def ClearContents(self):self.writes+=1;self.value=None;self.formula=''

class Sheet:
    ProtectContents=False
    def __init__(self,book):self.Parent=book;self.cell=Cell(self);self.lookups=0
    def Range(self,address):self.lookups+=1;return self.cell

class SessionWithoutUi(BoundLiteralSession):
    def _capture_before_copy(self,address):pass

def setup():
    book=NS(ReadOnly=False);sheet=Sheet(book);book.Worksheets=Collection(sheet)
    app=NS(Workbooks=Collection(book));event=threading.Event();event.set()
    session=SessionWithoutUi(app,book,{'Selected':sheet},lambda a,b:a is b,event)
    plan=AnalysisPlan(id='literal',title='literal',summary='literal',actions=[
        {'type':'writeValues','sheet':'Selected','range':'C1','values':[[1]]}])
    return session,plan,app,book,sheet,event

def test_single_write_readback_and_verified_restore_use_held_range():
    session,plan,_,_,sheet,_=setup()
    session.prepare(plan,True)
    assert session.commit()['writeCalls']==1
    assert session.commit()['writeCalls']==1
    assert sheet.cell.Value2==1 and sheet.cell.writes==1
    assert session.discard()['state']=='restored'
    assert session.discard()['restoreCalls']==1
    assert sheet.cell.Value2 is None and sheet.cell.writes==2
    assert sheet.lookups==1

@pytest.mark.parametrize('replacement_point',['before_prepare','after_prepare','after_verify'])
def test_same_name_replacement_never_receives_a_write(replacement_point):
    session,plan,app,book,sheet,event=setup()
    replacement=Sheet(book)
    if replacement_point!='before_prepare':session.prepare(plan,True)
    if replacement_point=='after_verify':session.verify()
    book.Worksheets.items=[replacement]
    with pytest.raises(NativeSessionError,match='SESSION_SHEET_REPLACED'):
        session.prepare(plan,True) if replacement_point=='before_prepare' else session.commit()
    assert replacement.cell.writes==0 and sheet.cell.writes==0

def test_replacement_during_actual_setter_cannot_redirect_to_new_sheet():
    session,plan,_,book,sheet,_=setup();session.prepare(plan,True)
    replacement=Sheet(book)
    sheet.cell.hook=lambda:setattr(book.Worksheets,'items',[replacement])
    with pytest.raises(NativeSessionError,match='SESSION_SHEET_REPLACED'):session.commit()
    assert replacement.cell.writes==0
    assert sheet.lookups==1 and sheet.cell.writes==1
    with pytest.raises(NativeSessionError):session.commit()
    assert replacement.cell.writes==0 and sheet.cell.writes==1

def test_reopened_same_path_and_disconnect_reject_old_authorization():
    session,plan,app,book,sheet,event=setup();session.prepare(plan,True)
    app.Workbooks.items=[NS(Worksheets=Collection(Sheet(book)),ReadOnly=False)]
    with pytest.raises(NativeSessionError,match='SESSION_BOOK_REPLACED'):session.commit()
    assert sheet.cell.writes==0
    session,plan,_,_,sheet,event=setup();session.prepare(plan,True);event.clear()
    with pytest.raises(NativeSessionError,match='SESSION_EXPIRED'):session.commit()
    assert sheet.cell.writes==0

def test_changed_result_does_not_get_overwritten_by_discard():
    session,plan,_,_,sheet,_=setup();session.prepare(plan,True);session.commit()
    sheet.cell.value=7
    with pytest.raises(NativeSessionError,match='SESSION_UNDO_CONFLICT'):session.discard()
    assert sheet.cell.value==7 and sheet.cell.writes==1

def test_guarded_minimum_rejects_formula_multi_cell_and_untrusted_plan():
    session,plan,*_=setup()
    with pytest.raises(NativeSessionError,match='SESSION_LITERAL_ONLY'):session.prepare(plan,False)
    plan.actions[0].range='C1:C2';plan.actions[0].values=[[1],[1]]
    with pytest.raises(NativeSessionError,match='SESSION_SINGLE_CELL_ONLY'):session.prepare(plan,True)

def test_protocol_rejects_paths_handles_and_wrong_operation_fields():
    base={'requestId':'12345678-1234-1234-1234-123456789abc','operation':'commit'}
    for fields in ({'hwnd':123},{'path':'C:/x.xlsx'},{'scope':{'workbookPathHash':'a'*64,'sheets':[{'index':1,'name':'X'}]}}):
        with pytest.raises(ValueError):WpsNativeSessionCommand.model_validate(base|fields)

def test_protocol_verify_calculated_result_requires_plan_and_task_id():
    base={'requestId':'12345678-1234-1234-1234-123456789abc','operation':'verifyCalculatedResult'}
    # plan present without taskId -> rejected; taskId present without plan -> rejected.
    with pytest.raises(ValueError):
        WpsNativeSessionCommand.model_validate({**base,'plan':{'id':'p','title':'t','summary':'s','actions':[]}})
    with pytest.raises(ValueError):
        WpsNativeSessionCommand.model_validate({**base,'taskId':'turn-x'})

class SourceSheet(Sheet):
    def __init__(self,book,values):
        super().__init__(book);self.values=values;self._lookups=0
    def Range(self,address):
        self._lookups+=1
        r=NS();r.Value2=self.values
        return r

def calculated_plan(target_sheet='Result',source_sheet='Source',source_range='A2:A4',
                    values=[[339]],ref='res_'+'a'*32):
    from server.app.local_results import local_results
    from server.app.models import PlanRequest
    from server.app.result_plan import compile_result_plan
    item = local_results.resolve('turn-1', ref)
    if item is not None:
        local_results.bind(task_id='turn-1', host_id='wps-et', workbook_name='test.xlsx',
            workbook_identity='wps-path:c:/test.xlsx', authorized_key='Source,Result', source_fingerprint=None)
        item.calculation_sources = [{'sheetName':source_sheet,'range':source_range,
                                    'valueFingerprint':input_fingerprint([[7],[11],[13]])}]
        request = PlanRequest.model_validate({'prompt':'write result','hostId':'wps-et', 'workbook':{
            'name':'test.xlsx','capturedAt':'2026-11-26T00:00:00Z','activeWorksheet':'Result',
            'worksheets':[{'name':n,'usedRange':'A1:E4','rowCount':4,'columnCount':5,'headers':[]}
                          for n in ('Source','Result')]}})
        return compile_result_plan(item,request,target_sheet=target_sheet,target_range='D2',include_header=False)
    return AnalysisPlan(id='computed',title='computed',summary='computed',localResultRef=ref,
        calculatedResultEvidence={'version':1,'resultRef':ref,
            'resultFingerprint':'calc:v1:00000000',
            'sources':[{'sheetName':source_sheet,'range':source_range,'valueFingerprint':input_fingerprint([[7],[11],[13]])}]},
        actions=[{'type':'writeValues','sheet':target_sheet,'range':'D2','values':values}])

def test_verify_calculated_result_positive_and_source_changed_negative():
    from server.app.local_results import local_results
    from server.app.calculated_evidence import input_fingerprint
    book=NS(ReadOnly=False, FullName='C:/test.xlsx', Name='test.xlsx')
    target=Sheet(book);source=SourceSheet(book,[[7],[11],[13]])
    book.Worksheets=Collection(target,source)
    app=NS(Workbooks=Collection(book));event=threading.Event();event.set()
    session=SessionWithoutUi(app,book,{'Result':target,'Source':source},lambda a,b:a is b,event)
    task='turn-1'
    # Register a real result whose rows equal the write value.
    from server.app.models import DataToolResult
    data=DataToolResult.model_validate({'requestId':'req-1','title':'t','headers':['v'],'rows':[[339]],
        'sourceSheets':['Source'],'scannedRows':1,'complete':True,'calculation':'sum','warnings':[]})
    item=local_results.register(task,data,None)
    plan=calculated_plan(values=[[339]],ref=item.handle)
    verdict=session.verify_calculated_result(plan,task)
    assert verdict['state']=='verified' and verdict['sheet']=='Result' and verdict['range']=='D2:D2'
    assert target.cell.writes==0 and source._lookups==1  # read-only, zero business writes
    # Source value changed -> source fingerprint mismatch -> refuse.
    source.values=[[7],[11],[99]]
    with pytest.raises(NativeSessionError,match='SESSION_SOURCE_CHANGED'):
        session.verify_calculated_result(plan,task)
    assert target.cell.writes==0
    local_results.release(task)

def test_verify_calculated_result_rejects_stale_or_foreign_ref():
    from server.app.local_results import local_results
    book=NS(ReadOnly=False, FullName='C:/test.xlsx', Name='test.xlsx')
    target=Sheet(book);source=SourceSheet(book,[[7],[11],[13]])
    book.Worksheets=Collection(target,source)
    app=NS(Workbooks=Collection(book));event=threading.Event();event.set()
    session=SessionWithoutUi(app,book,{'Result':target,'Source':source},lambda a,b:a is b,event)
    # A ref that is not registered for this task -> invalid.
    with pytest.raises(NativeSessionError,match='SESSION_RESULT_REF_INVALID'):
        session.verify_calculated_result(calculated_plan(ref='res_'+'b'*32),'turn-1')
    assert target.cell.writes==0

def test_verify_calculated_result_rejects_same_name_replacement():
    from server.app.local_results import local_results
    from server.app.models import DataToolResult
    book=NS(ReadOnly=False, FullName='C:/test.xlsx', Name='test.xlsx')
    target=Sheet(book);source=SourceSheet(book,[[7],[11],[13]])
    book.Worksheets=Collection(target,source)
    app=NS(Workbooks=Collection(book));event=threading.Event();event.set()
    session=SessionWithoutUi(app,book,{'Result':target,'Source':source},lambda a,b:a is b,event)
    data=DataToolResult.model_validate({'requestId':'req-1','title':'t','headers':['v'],'rows':[[339]],
        'sourceSheets':['Source'],'scannedRows':1,'complete':True,'calculation':'sum','warnings':[]})
    item=local_results.register('turn-1',data,None)
    plan=calculated_plan(ref=item.handle)
    # Replace the target sheet with a same-name object; the retained reference no longer matches.
    replacement=Sheet(book);book.Worksheets=Collection(replacement,source)
    with pytest.raises(NativeSessionError):
        session.verify_calculated_result(plan,'turn-1')
    assert replacement.cell.writes==0 and target.cell.writes==0
    local_results.release('turn-1')

def test_prepare_calculated_writes_once_readback_and_restore():
    from server.app.local_results import local_results
    from server.app.models import DataToolResult
    book=NS(ReadOnly=False, FullName='C:/test.xlsx', Name='test.xlsx')
    target=Sheet(book);source=SourceSheet(book,[[7],[11],[13]])
    book.Worksheets=Collection(target,source)
    app=NS(Workbooks=Collection(book));event=threading.Event();event.set()
    session=SessionWithoutUi(app,book,{'Result':target,'Source':source},lambda a,b:a is b,event)
    data=DataToolResult.model_validate({'requestId':'req-1','title':'t','headers':['v'],'rows':[[339]],
        'sourceSheets':['Source'],'scannedRows':1,'complete':True,'calculation':'sum','warnings':[]})
    item=local_results.register('turn-1',data,None)
    plan=calculated_plan(ref=item.handle)
    result=session.prepare_calculated(plan,'turn-1')
    assert result['state']=='prepared'
    # Value is not baked in: commit writes the plan value exactly once, then readback.
    assert session.commit()['writeCalls']==1
    assert target.cell.Value2==339 and target.cell.writes==1
    assert session.commit()['writeCalls']==1 and target.cell.writes==1
    # Discard restores the empty before-state.
    assert session.discard()['state']=='restored'
    assert target.cell.Value2 is None and target.cell.writes==2
    local_results.release('turn-1')

def test_prepare_calculated_rejects_source_change_before_any_write():
    from server.app.local_results import local_results
    from server.app.models import DataToolResult
    book=NS(ReadOnly=False, FullName='C:/test.xlsx', Name='test.xlsx')
    target=Sheet(book);source=SourceSheet(book,[[7],[11],[13]])
    book.Worksheets=Collection(target,source)
    app=NS(Workbooks=Collection(book));event=threading.Event();event.set()
    session=SessionWithoutUi(app,book,{'Result':target,'Source':source},lambda a,b:a is b,event)
    data=DataToolResult.model_validate({'requestId':'req-1','title':'t','headers':['v'],'rows':[[339]],
        'sourceSheets':['Source'],'scannedRows':1,'complete':True,'calculation':'sum','warnings':[]})
    item=local_results.register('turn-1',data,None)
    plan=calculated_plan(ref=item.handle)
    source.values=[[7],[11],[99]]  # source changed before prepare
    with pytest.raises(NativeSessionError,match='SESSION_SOURCE_CHANGED'):
        session.prepare_calculated(plan,'turn-1')
    assert target.cell.writes==0
    local_results.release('turn-1')


@pytest.mark.parametrize('change', ['receipt', 'target', 'source_receipt', 'foreign_task', 'other_ref_same_value', 'source_after_prepare', 'expired_after_prepare'])
def test_calculated_compiler_binding_and_precommit_recheck(change):
    from server.app.local_results import local_results
    from server.app.models import DataToolResult
    book=NS(ReadOnly=False, FullName='C:/test.xlsx', Name='test.xlsx')
    target=Sheet(book);source=SourceSheet(book,[[7],[11],[13]])
    book.Worksheets=Collection(target,source)
    event=threading.Event();event.set()
    session=SessionWithoutUi(NS(Workbooks=Collection(book)),book,
        {'Result':target,'Source':source},lambda a,b:a is b,event)
    data=DataToolResult.model_validate({'requestId':'req-guard','title':'synthetic','headers':['v'],
        'rows':[[339]],'sourceSheets':['Source'],'scannedRows':3,'complete':True,'calculation':'sum','warnings':[]})
    item=local_results.register('turn-1',data,None)
    try:
        plan=calculated_plan(ref=item.handle)
        task='turn-1'
        if change == 'receipt':
            plan.calculatedResultEvidence.resultFingerprint='calc:v1:00000000'
        elif change == 'target':
            plan.actions[0].range='E2'
        elif change == 'source_receipt':
            plan.calculatedResultEvidence.sources[0].range='B2:B4'
        elif change == 'foreign_task':
            task='other-task'
        elif change == 'other_ref_same_value':
            other=local_results.register('turn-1',data,None)
            plan.localResultRef=other.handle
            plan.calculatedResultEvidence.resultRef=other.handle
        if change.endswith('after_prepare'):
            session.prepare_calculated(plan,task)
            if change == 'source_after_prepare':
                source.values=[[7],[11],[99]]
            else:
                local_results.discard(item.handle)
            with pytest.raises(NativeSessionError):
                session.commit()
        else:
            with pytest.raises(NativeSessionError):
                session.prepare_calculated(plan,task)
        assert target.cell.Value2 is None and target.cell.writes == 0
        assert session.write_calls == 0 and session.restore_calls == 0
    finally:
        local_results.release('turn-1')


def test_compiler_receipt_survives_integral_double_json_roundtrip():
    from server.app.local_results import local_results
    from server.app.models import DataToolResult
    from server.app.result_plan import compiled_result_plan_seal
    item=local_results.register('turn-1',DataToolResult.model_validate({
        'requestId':'req-roundtrip','title':'synthetic','headers':['v'],'rows':[[339.0]],
        'sourceSheets':['Source'],'scannedRows':3,'complete':True,'calculation':'sum','warnings':[]}),None)
    try:
        plan=calculated_plan(ref=item.handle)
        copy=plan.model_copy(deep=True)
        copy.actions[0].values=[[339]]
        assert compiled_result_plan_seal(copy) in item.compiled_plan_seals
    finally:
        local_results.release('turn-1')
