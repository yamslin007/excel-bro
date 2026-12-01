"""One actual transaction and paired navigation; no replacement writes."""
from types import SimpleNamespace as NS
import threading
import pytest
from server.app.models import AnalysisPlan
from server.app.wps_multisheet_session import MultiSheetLiteralSession
from server.app.wps_native_session import NativeSessionError
from server.app.wps_instance_strip import sheets_packet
from server.tests.test_wps_panel_comparison import Collection

class Cell:
    MergeCells=False;HasFormula=False
    def __init__(self,sheet,address,value):
        self.Parent=sheet;self.value=value;self.writes=0;self.hook=None;self.read_hook=None
        self.Column=ord(address[0])-64;self.Row=int(address[1:])
    @property
    def Value2(self):
        hook=self.read_hook;self.read_hook=None
        if hook:hook()
        return self.value
    @Value2.setter
    def Value2(self,value):
        self.writes+=1;self.value=value
        if self.hook:self.hook()
    @property
    def Formula(self):return self.value if self.value is not None else ''
    def Select(self):self.Parent.Activate()

class Window:
    Visible=True;ScrollRow=1;ScrollColumn=1
    def __init__(self,book):self.book=book;self.Application=book.app;self.Caption=book.Name;self.ActiveSheet=None
    def Activate(self):self.Application.ActiveWorkbook=self.book
    @property
    def VisibleRange(self):return NS(Parent=self.ActiveSheet,Areas=Collection(1),Row=self.ScrollRow,Column=self.ScrollColumn,Rows=NS(Count=20),Columns=NS(Count=9))

class Sheet:
    ProtectContents=False
    def __init__(self,book,name,address,value):
        self.Parent=book;self.Name=name;self.address=address;self.cell=Cell(self,address,value);self.lookups=0
    def Range(self,address):assert address==self.address;self.lookups+=1;return self.cell
    def Activate(self):self.Parent.Windows.Item(1).ActiveSheet=self;self.Parent.Windows.Item(1).Activate()
    def Copy(self,before=None,after=None):
        app=self.Parent.app
        book=Book(app,'before',False) if after is None else after.Parent
        copied=Sheet(book,self.Name,self.address,self.cell.value);book.Worksheets.items.append(copied)
        if after is None:app.Workbooks.items.append(book);app.copies+=1
        copied.Activate()

class Book:
    ReadOnly=False
    def __init__(self,app,name,saved=True):
        self.app=app;self.Name=name;self.Saved=saved;self.Worksheets=Collection();self.Windows=Collection(Window(self))

class Component:
    ProtocolVersion=1;FactoryReady=True;ImplementationVersion='test-v4'
    def __init__(self):self.state='closed';self.acks=[];self.inspect=None
    def OpenComparison(self,*args):self.state='ready';return self.state
    def ReadState(self,*args):return self.state
    def ConfigureSheets(self,nonce,names,selected):
        if self.inspect:self.inspect(selected)
        self.acks.append((tuple(names),selected));self.state='ready'
    def CloseComparison(self,*args):self.state='closed'

def fixture():
    app=NS(copies=0,Workbooks=Collection(),ScreenUpdating=True);book=Book(app,'original');app.Workbooks.items.append(book)
    specifications=[('结果1','B2',20,24),('结果2','E7',130,135),('结果3','H12',90,99)]
    for name,address,value,_ in specifications:book.Worksheets.items.append(Sheet(book,name,address,value))
    control=Sheet(book,'未授权','C1',999);book.Worksheets.items.append(control)
    book.Worksheets.Item(1).Activate();calls=[]
    app.Windows=NS(SyncScrollingSideBySide=False,CompareSideBySideWith=lambda caption:calls.append('compare') or True,BreakSideBySide=lambda:calls.append('break') or True)
    alive=threading.Event();alive.set()
    session=MultiSheetLiteralSession(app,book,{s.Name:s for s in book.Worksheets.items[:3]},lambda a,b:a is b,alive)
    session.component=Component()
    plan=AnalysisPlan(id='multi',title='multi',summary='multi',actions=[dict(type='writeValues',sheet=n,range=a,values=[[v]]) for n,a,_,v in specifications])
    return session,plan,app,book,calls,alive

def test_one_transaction_one_before_book_and_required_navigation_sequence():
    s,p,app,book,calls,_=fixture();receipt=s.prepare(p,True)
    assert [t['beforeValue'] for t in receipt['targets']]==[20,130,90]
    assert receipt['writeProgress'] == dict(totalActions=3, verifiedActions=0, inFlightActionIndex=None)
    assert app.copies==1 and app.Workbooks.Count==2 and s.before_copy.Worksheets.Count==3
    committed = s.commit()
    assert committed['writeCalls']==3 and s.commit()==committed
    assert committed['writeProgress'] == dict(totalActions=3, verifiedActions=3, inFlightActionIndex=None)
    assert [t.cell.writes for t in s.targets]==[1,1,1]
    s.show_comparison();s.configure_comparison();pair=(s.original_window,s.copy_window,s.before_copy)
    def proof(index):
        t=s.targets[index]
        assert s.original_window.ActiveSheet is t.sheet and s.copy_window.ActiveSheet is t.copy_sheet
        assert t.cell.value==t.expected and t.copy_cell.value==t.before[0]
        assert s.original_window.ScrollRow==s.copy_window.ScrollRow
        assert s.original_window.ScrollColumn==s.copy_window.ScrollColumn
    s.component.inspect=proof
    for index in (2,1,2):
        old=s.selected;s.component.state=f'navigate:{index}'
        assert s.component.acks[-1][1]==old
        assert s.read_comparison()['comparisonSheet']==s.targets[index].name
        assert (s.original_window,s.copy_window,s.before_copy)==pair
    assert calls==['compare'] and app.copies==1 and s.write_calls==3
    assert all(t.sheet.lookups==1 and t.copy_sheet.lookups==1 for t in s.targets)
    s.hide_comparison();s.show_comparison();assert s.before_copy is pair[2]
    assert s.discard()['restoreCalls']==3 and s.discard()['restoreCalls']==3
    assert [t.cell.value for t in s.targets]==[20,130,90] and book.Worksheets.Item(4).cell.writes==0

@pytest.mark.parametrize('change',['replace','disconnect','reopen'])
def test_identity_loss_before_commit_never_writes_replacement(change):
    s,p,app,book,_,alive=fixture();s.prepare(p,True)
    replacement=Sheet(book,'结果1','B2',20)
    if change=='replace':book.Worksheets.items[0]=replacement
    elif change=='disconnect':alive.clear()
    else:app.Workbooks.items[0]=Book(app,'original')
    with pytest.raises(NativeSessionError):s.commit()
    assert replacement.cell.writes==0 and s.write_calls==0

def test_replacement_between_setters_stops_before_writing_second_target():
    s,p,_,book,_,_=fixture();s.prepare(p,True)
    replacement=Sheet(book,'结果2','E7',130)
    s.targets[0].cell.hook=lambda:book.Worksheets.items.__setitem__(1,replacement)
    with pytest.raises(NativeSessionError):s.commit()
    assert s.write_calls==1 and replacement.cell.writes==0 and s.targets[1].cell.writes==0
    assert s.verified_actions == 0 and s.write_in_flight and s.targets[0].after is None
    with pytest.raises(NativeSessionError):s.commit()

def test_checkpoint_separates_failed_readback_from_verified_prefix():
    s, plan, _, _, _, _ = fixture()
    s.prepare(plan, True)
    second = s.targets[1].cell
    second.hook = lambda: setattr(second, 'value', -1)

    with pytest.raises(NativeSessionError, match='SESSION_READBACK_FAILED'):
        s.commit()

    result = s.inspect()
    assert result['state'] == 'applying'
    assert result['writeProgress'] == dict(totalActions=3, verifiedActions=1, inFlightActionIndex=1)
    assert [target.after is not None for target in s.targets] == [True, False, False]
    with pytest.raises(NativeSessionError, match='SESSION_WRITE_CHECKPOINT_CHANGED'):
        s._claim_frozen_write(plan.id, 0, 1)
    with pytest.raises(NativeSessionError, match='SESSION_NOT_PREPARED'):
        s.commit()
    with pytest.raises(NativeSessionError, match='SESSION_UNDO_CONFLICT'):
        s.discard()
    assert [target.cell.writes for target in s.targets] == [1, 1, 0]


def test_checkpoint_has_no_inflight_action_when_next_target_changed_before_setter():
    s, plan, _, _, _, _ = fixture()
    s.prepare(plan, True)
    third = s.targets[2].cell
    s.targets[1].cell.hook = lambda: setattr(third, 'value', -1)

    with pytest.raises(NativeSessionError, match='SESSION_BEFORE_CHANGED'):
        s.commit()

    assert s.inspect()['writeProgress'] == dict(totalActions=3, verifiedActions=2, inFlightActionIndex=None)
    assert [target.cell.writes for target in s.targets] == [1, 1, 0]


def freeze_after_second_write(session, plan):
    session.prepare(plan, True)
    owner_active = threading.Event()
    owner_active.set()
    session.targets[1].cell.hook = owner_active.clear
    with pytest.raises(NativeSessionError, match='SESSION_EXPIRED'):
        session._commit_owned_write(0, owner_active)
    assert session.state == 'frozen'
    assert session.inspect()['writeProgress'] == dict(totalActions=3, verifiedActions=2, inFlightActionIndex=None)
    return owner_active


def test_internal_claim_rotates_once_and_only_writes_unverified_suffix():
    s, plan, _, _, _, _ = fixture()
    old_owner = freeze_after_second_write(s, plan)
    for plan_id, cursor in (('other', 2), (plan.id, 1)):
        with pytest.raises(NativeSessionError, match='SESSION_WRITE_CHECKPOINT_CHANGED'):
            s._claim_frozen_write(plan_id, 0, cursor)
    generation = s._claim_frozen_write(plan.id, 0, 2)
    assert generation == 1
    with pytest.raises(NativeSessionError, match='SESSION_WRITE_OWNER_CHANGED'):
        s._claim_frozen_write(plan.id, 0, 2)
    old_owner.set()
    with pytest.raises(NativeSessionError, match='SESSION_WRITE_OWNER_CHANGED'):
        s._commit_owned_write(0, old_owner)
    assert [target.cell.writes for target in s.targets] == [1, 1, 0]

    current_owner = threading.Event()
    current_owner.set()
    receipt = s._commit_owned_write(generation, current_owner)
    assert receipt['state'] == 'verified' and receipt['writeCalls'] == 3
    assert [target.cell.writes for target in s.targets] == [1, 1, 1]
    assert [target.cell.value for target in s.targets] == [24, 135, 99]
    assert s._commit_owned_write(generation, current_owner) == receipt
    with pytest.raises(NativeSessionError, match='SESSION_WRITE_OWNER_CHANGED'):
        s.discard()
    assert s._discard_owned_write(generation)['restoreCalls'] == 3
    assert [target.cell.value for target in s.targets] == [20, 130, 90]


@pytest.mark.parametrize('change,code', [
    ('prefix', 'SESSION_RESULT_CHANGED'), ('suffix', 'SESSION_BEFORE_CHANGED'),
    ('copy', 'SESSION_COPY_CHANGED'), ('replace', 'SESSION_SHEET_REPLACED'),
    ('reopen', 'SESSION_BOOK_REPLACED'), ('expire', 'SESSION_EXPIRED'),
])
def test_frozen_claim_revalidates_scope_and_material_without_writing(change, code):
    s, plan, app, book, _, alive = fixture()
    freeze_after_second_write(s, plan)
    if change == 'prefix':
        s.targets[0].cell.value = 25
    elif change == 'suffix':
        s.targets[2].cell.value = 91
    elif change == 'copy':
        s.targets[0].copy_cell.value = 21
    elif change == 'replace':
        book.Worksheets.items[2] = Sheet(book, '结果3', 'H12', 90)
    elif change == 'reopen':
        app.Workbooks.items[0] = Book(app, book.Name)
    elif change == 'expire':
        alive.clear()
    with pytest.raises(NativeSessionError, match=code):
        s._claim_frozen_write(plan.id, 0, 2)
    assert s.state == 'frozen' and s._write_generation == 0
    assert [target.cell.writes for target in s.targets] == [1, 1, 0]
    if change == 'replace':
        assert book.Worksheets.items[2].cell.writes == 0

def test_claimed_suffix_refuses_a_same_name_replacement_before_its_setter():
    session, plan, _, book, _, alive = fixture()
    freeze_after_second_write(session, plan)
    generation = session._claim_frozen_write(plan.id, 0, 2)
    assert generation == 1 and session.state == 'resuming'

    original = book.Worksheets.Item(3)
    replacement = Sheet(book, original.Name, 'H12', original.cell.value)
    book.Worksheets.items[2] = replacement
    with pytest.raises(NativeSessionError, match='SESSION_SHEET_REPLACED'):
        session._commit_owned_write(generation, alive)

    assert [t.cell.writes for t in session.targets] == [1, 1, 0]
    assert replacement.cell.writes == 0
    assert original.cell.value == replacement.cell.value == 90
    assert session.verified_actions == session.write_calls == 2
    assert not session.write_in_flight and session.restore_calls == 0
    assert book.Worksheets.Item(4).cell.writes == 0


def test_conflict_preflight_does_not_restore_prefix():
    s,p,_,_,_,_=fixture();s.prepare(p,True);s.commit();s.targets[-1].cell.value=666
    with pytest.raises(NativeSessionError):s.discard()
    assert s.restore_calls==0 and s.targets[0].cell.value==24

def test_failed_pair_does_not_acknowledge_label_or_ordinal():
    s,p,_,_,_,_=fixture();s.prepare(p,True);s.commit();s.show_comparison();s.configure_comparison()
    s.targets[2].sheet.Activate=lambda:None;s.component.state='navigate:2'
    with pytest.raises(NativeSessionError):s.read_comparison()
    assert s.selected==0 and len(s.component.acks)==1 and s.write_calls==3
    assert s.application.ScreenUpdating is True

def test_read_batch_rejects_identity_loss_before_returning_any_receipt():
    s,p,_,book,_,_=fixture();s.prepare(p,True);s.commit()
    replacement=Sheet(book,'结果3','H12',90)
    s.targets[0].cell.read_hook=lambda:book.Worksheets.items.__setitem__(2,replacement)
    with pytest.raises(NativeSessionError,match='SHEET_REPLACED'):s.inspect()
    assert replacement.cell.writes==0 and s.write_calls==3

@pytest.mark.parametrize('change',['replace','disconnect','reopen','copy-value','result-value'])
def test_navigation_batch_rejects_mid_switch_change_before_acknowledgement(change):
    s,p,app,book,_,alive=fixture();s.prepare(p,True);s.commit();s.show_comparison();s.configure_comparison()
    replacement=Sheet(book,'结果3','H12',90)
    original=s.targets[2].sheet.Activate
    def activate():
        original()
        if change=='replace':book.Worksheets.items[2]=replacement
        elif change=='disconnect':alive.clear()
        elif change=='reopen':app.Workbooks.items[0]=Book(app,'original')
        elif change=='copy-value':s.targets[1].copy_cell.value=888
        else:s.targets[1].cell.value=888
    s.targets[2].sheet.Activate=activate;s.component.state='navigate:2'
    with pytest.raises(NativeSessionError):s.read_comparison()
    assert s.selected==0 and len(s.component.acks)==1
    assert app.ScreenUpdating is True and replacement.cell.writes==0
    assert s.write_calls==3 and s.restore_calls==0

def test_idle_comparison_read_batch_rejects_identity_loss_before_reply():
    s,p,_,book,_,_=fixture();s.prepare(p,True);s.commit();s.show_comparison();s.configure_comparison()
    replacement=Sheet(book,'结果3','H12',90)
    s.targets[0].cell.read_hook=lambda:book.Worksheets.items.__setitem__(2,replacement)
    with pytest.raises(NativeSessionError):s.read_comparison()
    assert replacement.cell.writes==0 and s.write_calls==3 and len(s.component.acks)==1

@pytest.mark.parametrize('change',['replace','disconnect','reopen','copy-value','result-value'])
def test_entry_final_proof_rejects_change_during_native_mount_and_retains_copy(change):
    s,p,app,book,_,alive=fixture();s.prepare(p,True);s.commit()
    retained=s.before_copy;replacement=Sheet(book,'结果1','B2',20)
    original=s.component.OpenComparison
    def mount(*args):
        result=original(*args)
        if change=='replace':book.Worksheets.items[0]=replacement
        elif change=='disconnect':alive.clear()
        elif change=='reopen':app.Workbooks.items[0]=Book(app,'original')
        elif change=='copy-value':s.targets[1].copy_cell.value=888
        else:s.targets[1].cell.value=888
        return result
    s.component.OpenComparison=mount
    with pytest.raises(NativeSessionError):s.show_comparison()
    assert s.before_copy is retained and s.comparison_nonce and not s.navigation_configured
    assert not s.component.acks and s.write_calls==3 and replacement.cell.writes==0 and s.restore_calls==0
    assert app.ScreenUpdating is True

def test_repeat_ready_sheet_receipt_never_reselects_or_resets_scrolled_view():
    s,p,_,_,calls,_=fixture();s.prepare(p,True);s.commit();s.show_comparison();s.configure_comparison()
    s.original_window.ScrollRow=s.copy_window.ScrollRow=10
    s.targets[0].sheet.Activate=lambda:pytest.fail('Must not repeat a verified selection')
    assert s.show_comparison('结果1')['state']=='ready'
    assert s.original_window.ScrollRow==s.copy_window.ScrollRow==10
    assert calls==['compare'] and len(s.component.acks)==1 and s.write_calls==3

@pytest.mark.parametrize('previous',[True,False])
def test_pair_switch_batches_repaint_and_restores_previous_setting(previous):
    s,p,app,_,_,_=fixture();s.prepare(p,True);s.commit();s.show_comparison();s.configure_comparison();app.ScreenUpdating=previous
    original=s.targets[2].sheet.Activate
    def activate():
        assert app.ScreenUpdating is False
        original()
    s.targets[2].sheet.Activate=activate;s.component.state='navigate:2'
    assert s.read_comparison()['comparisonSheet']=='结果3'
    assert app.ScreenUpdating is previous and s.write_calls==3

def test_plan_scope_and_navigation_packet_are_bounded():
    s,p,app,_,_,_=fixture();p.actions[-1].sheet='未授权'
    with pytest.raises(NativeSessionError):s.prepare(p,True)
    assert app.copies==0 and s.write_calls==0
    nonce='12345678-1234-1234-1234-123456789abc'
    assert len(sheets_packet(nonce,['结果1','结果2','结果3'],0))==552
    for names,index in [([],0),(['x','x'],0),(['x'],-1),(['x'],1),(['x'*32],0),(['x\0y'],0)]:
        with pytest.raises(ValueError):sheets_packet(nonce,names,index)
