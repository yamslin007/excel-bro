import uuid
import pytest
from server.app.wps_instance_strip import packet,PACKET,MAGIC
from server.app.wps_native_session import NativeSessionError
from server.tests.test_wps_panel_comparison import session_fixture

@pytest.mark.parametrize('change',['unchanged','removed','reused'])
def test_module_address_is_only_a_hint_and_is_revalidated_on_every_command(monkeypatch,tmp_path,change):
    import sys
    from types import SimpleNamespace as NS
    from server.app.wps_instance_strip import WpsInstanceStrip
    component=WpsInstanceStrip.__new__(WpsInstanceStrip);component.pid=123;component.path=tmp_path/'strip.xll'
    modules=[10,20,30];paths={10:str(tmp_path/'host.dll'),20:str(component.path),30:str(tmp_path/'other.dll')}
    calls=[];closed=[]
    monkeypatch.setitem(sys.modules,'win32api',NS(OpenProcess=lambda *args:NS(Close=lambda:closed.append(True))))
    monkeypatch.setitem(sys.modules,'win32process',NS(EnumProcessModules=lambda handle:list(modules),
        GetModuleFileNameEx=lambda handle,module:calls.append(module) or paths[module]))
    assert component._loaded() is True and calls==[10,20]
    calls.clear()
    if change=='removed':modules.remove(20)
    elif change=='reused':paths[20]=str(tmp_path/'replacement.dll')
    assert component._loaded() is (change=='unchanged')
    assert calls==([] if change=='removed' else [20]) and len(closed)==2

def test_fixed_packet_has_no_script_path_or_arbitrary_operation():
    nonce=str(uuid.uuid4())
    fields=PACKET.unpack(packet(1,nonce,11,22,24,30))
    assert len(packet(1,nonce,11,22,24,30))==56
    assert fields==(MAGIC,1,1,24,30,0,11,22,uuid.UUID(nonce).bytes)
    for args in [(0,nonce),(4,nonce),(2,nonce,11),(1,nonce,11,11,24,30),(1,nonce,11,22,1,30),(1,nonce,11,22,24,1)]:
        with pytest.raises(ValueError):packet(*args)

class InstanceComponent:
    ProtocolVersion=1;FactoryReady=True;ImplementationVersion='1.0.0.3-instance-xll'
    def __init__(self):self.calls=[];self.state='closed'
    def OpenComparison(self,before,after,nonce,height,seconds):
        self.calls.append(('open',before,after));self.state='ready';return self.state
    def ReadState(self,nonce):return self.state
    def CloseComparison(self,nonce):self.calls.append(('close',));self.state='closed'

def test_instance_strip_reuses_held_pair_and_preserves_restore_state(monkeypatch):
    session,_,_,sheet,copy,before,left,right,_,_=session_fixture()
    component=InstanceComponent()
    monkeypatch.setattr('server.app.wps_instance_strip.WpsInstanceStrip',lambda app,error:component)
    for _ in range(2):
        assert session.show_comparison()['state']=='ready'
        assert component.calls[-1]==('open',left,right)
        assert session.read_comparison()['state']=='ready'
        assert session.hide_comparison()=={'state':'suspended','copyRetained':True}
        assert session.before_copy is copy and left.Visible is False
    assert session.state=='verified' and sheet.cell.writes==1 and before.cell.writes==0 and session.restore_calls==0

def test_identity_failure_stops_before_loading_or_displaying_component(monkeypatch):
    session,_,original,sheet,_,before,_,_,_,_=session_fixture()
    called=[]
    monkeypatch.setattr('server.app.wps_instance_strip.WpsInstanceStrip',lambda *args:called.append(1))
    original.Worksheets.items=[]
    with pytest.raises(NativeSessionError,match='SESSION_SHEET_REPLACED'):session.show_comparison()
    assert called==[] and sheet.cell.writes==1 and before.cell.writes==0

def test_strip_poll_allows_scrolling_off_target_without_rebinding_or_writing(monkeypatch):
    session,_,_,sheet,_,before,left,right,_,_=session_fixture()
    component=InstanceComponent()
    monkeypatch.setattr('server.app.wps_instance_strip.WpsInstanceStrip',lambda app,error:component)
    session.show_comparison()
    for window in [left,right]:window.VisibleRange.Row=9;window.VisibleRange.Column=4
    assert session.read_comparison()['state']=='ready'
    assert session.sheet is sheet and session.copy_sheet is before
    assert sheet.cell.writes==1 and before.cell.writes==0 and session.restore_calls==0
    assert session.hide_comparison()['copyRetained'] is True

def test_initial_strip_open_still_requires_changed_cell_on_screen(monkeypatch):
    session,_,_,_,_,_,left,_,_,_=session_fixture()
    monkeypatch.setattr('server.app.wps_instance_strip.WpsInstanceStrip',lambda app,error:InstanceComponent())
    left.VisibleRange.Row=9
    with pytest.raises(NativeSessionError,match='TARGET_NOT_VISIBLE'):session.show_comparison()

@pytest.mark.parametrize('change',['activeSheet','visibleParent','sheetReplacement','windowReplacement','disconnect'])
def test_scrolled_strip_poll_still_rejects_identity_window_and_session_changes(monkeypatch,change):
    from types import SimpleNamespace as NS
    session,_,original,sheet,_,before,left,right,_,alive=session_fixture()
    monkeypatch.setattr('server.app.wps_instance_strip.WpsInstanceStrip',lambda app,error:InstanceComponent())
    session.show_comparison();left.VisibleRange.Row=right.VisibleRange.Row=9
    if change=='activeSheet':right.ActiveSheet=NS(Parent=original)
    elif change=='visibleParent':left.VisibleRange.Parent=sheet
    elif change=='sheetReplacement':original.Worksheets.items=[NS(Parent=original)]
    elif change=='windowReplacement':original.Windows.items=[NS()]
    else:alive.clear()
    with pytest.raises(NativeSessionError):session.read_comparison()
    assert sheet.cell.writes==1 and before.cell.writes==0 and session.restore_calls==0
