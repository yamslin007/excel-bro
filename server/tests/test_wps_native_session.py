from types import SimpleNamespace as NS
import threading
import pytest
from server.app.models import AnalysisPlan
from server.app.wps_native_session import BoundLiteralSession, NativeSessionError
from server.app.wps_native_session_api import WpsNativeSessionCommand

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
