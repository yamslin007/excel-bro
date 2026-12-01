"""Panel presentation must not invoke the optional strip or weaken held identity."""
from types import SimpleNamespace as NS
import threading
import pytest
from server.app.models import AnalysisPlan, WpsNativeSessionCommand
from server.app.wps_native_session import BoundLiteralSession, NativeSessionError

class Collection:
    def __init__(self,*items):self.items=list(items)
    @property
    def Count(self):return len(self.items)
    def Item(self,index):return self.items[index-1]

class App(NS):
    @property
    def COMAddIns(self):raise AssertionError('Panel route must never discover/connect the strip')

class Cell:
    MergeCells=False;Row=1;Column=3
    def __init__(self,sheet):self.Parent=sheet;self.value=None;self.writes=0
    @property
    def Value2(self):return self.value
    @Value2.setter
    def Value2(self,value):self.writes+=1;self.value=value
    @property
    def Formula(self):return self.value if self.value is not None else ''
    @property
    def HasFormula(self):return False
    def Select(self):pass

def session_fixture(initially_other=False):
    app=App();original=NS(Name='original',Saved=True,ReadOnly=False)
    copy=NS(Name='before',Saved=False,ReadOnly=False)
    sheet=NS(Name='Selected',Parent=original,ProtectContents=False);before=NS(Name='Selected',Parent=copy,ProtectContents=False)
    sheet.cell=Cell(sheet);before.cell=Cell(before)
    sheet.Range=lambda address:sheet.cell;before.Range=lambda address:before.cell
    sheet.Activate=lambda:None;before.Activate=lambda:None
    original.Worksheets=Collection(sheet);copy.Worksheets=Collection(before)
    def window(book,target):
        return NS(Application=app,ActiveSheet=target,Visible=True,Caption=book.Name,Activate=lambda:None,
                  VisibleRange=NS(Parent=target,Areas=Collection(1),Row=1,Column=1,Rows=NS(Count=30),Columns=NS(Count=8)))
    left,right=window(copy,before),window(original,sheet)
    if initially_other:
        source=NS(Name='Source',Parent=original)
        original.Worksheets.items.append(source)
        right.ActiveSheet=source
        sheet.Activate=lambda:setattr(right,'ActiveSheet',sheet)
    original.Windows=Collection(right);copy.Windows=Collection(left)
    app.Workbooks=Collection(original)
    calls=[]
    app.Windows=NS(SyncScrollingSideBySide=False,
        CompareSideBySideWith=lambda caption:calls.append(('compare',caption)) or True,
        BreakSideBySide=lambda:calls.append(('break',)) or True)
    def make_copy():app.Workbooks.items.append(copy);app.ActiveWorkbook=copy
    sheet.Copy=make_copy
    alive=threading.Event();alive.set()
    session=BoundLiteralSession(app,original,{'Selected':sheet},lambda a,b:a is b,alive)
    plan=AnalysisPlan(id='literal',title='literal',summary='literal',actions=[
        {'type':'writeValues','sheet':'Selected','range':'C1','values':[[1]]}])
    session.prepare(plan,True);session.commit()
    return session,app,original,sheet,copy,before,left,right,calls,alive

def test_preparation_positions_retained_target_when_source_sheet_was_active():
    session,_,_,sheet,_,before,_,right,_,_=session_fixture(initially_other=True)
    assert right.ActiveSheet is sheet
    assert session.read_panel_comparison()['state']=='suspended'
    assert sheet.cell.writes==1 and before.cell.writes==0

def test_panel_enter_exit_reenter_retains_same_before_copy_and_pending_write():
    session,app,original,sheet,copy,before,left,right,calls,_=session_fixture()
    assert session.read_panel_comparison()['state']=='suspended'
    assert session.show_panel_comparison()['state']=='ready'
    assert session.hide_panel_comparison()=={'state':'suspended','copyRetained':True}
    assert session.before_copy is copy and copy in app.Workbooks.items and left.Visible is False
    assert session.state=='verified' and sheet.cell.value==1 and before.cell.value is None
    assert session.show_panel_comparison()['state']=='ready'
    session.hide_panel_comparison()
    assert calls==[('compare','before'),('break',),('compare','before'),('break',)]
    assert sheet.cell.writes==1 and before.cell.writes==0 and session.restore_calls==0

@pytest.mark.parametrize('change',['sheet','window','disconnect'])
def test_changed_authorized_identity_or_window_stops_panel_before_layout(change):
    session,app,original,sheet,copy,before,left,right,calls,alive=session_fixture()
    if change=='sheet':original.Worksheets.items=[NS(Parent=original)]
    elif change=='window':original.Windows.items=[NS()]
    else:alive.clear()
    with pytest.raises(NativeSessionError):session.show_panel_comparison()
    assert calls==[] and sheet.cell.writes==1 and before.cell.writes==0

def test_offscreen_target_is_rejected_and_owned_pair_can_still_be_suspended():
    session,_,_,sheet,_,before,left,_,calls,_=session_fixture()
    left.VisibleRange.Column=4
    with pytest.raises(NativeSessionError,match='TARGET_NOT_VISIBLE'):session.show_panel_comparison()
    assert session.before_copy is not None
    session.hide_panel_comparison()
    assert calls==[('compare','before'),('break',)] and sheet.cell.writes==1 and before.cell.writes==0

def test_panel_ui_commands_cannot_accept_path_handle_plan_or_scope():
    for operation in ('showPanelComparison','readPanelComparison','hidePanelComparison'):
        base={'requestId':'12345678-1234-1234-1234-123456789abc','operation':operation}
        assert WpsNativeSessionCommand.model_validate(base).operation==operation
        for fields in ({'path':'C:/other.xlsx'},{'hwnd':123},{'trustedLiteral':True},
                       {'scope':{'workbookPathHash':'a'*64,'sheets':[{'index':1,'name':'Other'}]}}):
            with pytest.raises(ValueError):WpsNativeSessionCommand.model_validate(base|fields)
