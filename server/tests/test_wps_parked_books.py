"""Existing hidden before-copies are read-only background, never new snapshots."""
from types import SimpleNamespace as NS
import pytest
from server.tests.test_wps_multisheet_session import fixture, Collection
from server.app.wps_native_session import NativeSessionError


class Background:
    def __init__(self, visible=False):
        self.view=NS(Visible=visible)
        self.Windows=Collection(self.view)
    @property
    def Worksheets(self):raise AssertionError('Never read background worksheet data')
    def Close(self,*args):raise AssertionError('Never close a background workbook')
    def Save(self):raise AssertionError('Never save a background workbook')


def test_parked_book_is_preserved_while_new_task_uses_fresh_before_copy_and_same_authorized_cells():
    s,p,app,book,calls,_=fixture();background=Background();app.Workbooks.items.append(background)
    s.prepare(p,True);fresh=s.before_copy
    assert fresh is not background and app.copies==1 and app.Workbooks.Count==3
    assert s.commit()['writeCalls']==3
    s.show_comparison();s.configure_comparison();s.hide_comparison();s.show_comparison();s.hide_comparison()
    assert s.before_copy is fresh and s.discard()['restoreCalls']==3
    assert background in app.Workbooks.items and background.Windows.items==[background.view] and background.view.Visible is False
    assert [t.copy_cell.value for t in s.targets]==[20,130,90]
    assert all(t.cell.writes==2 and t.copy_cell.writes==0 and t.sheet.lookups==1 for t in s.targets)


@pytest.mark.parametrize('mode',['visible','extra_window','over_limit'])
def test_unsupported_background_layout_is_refused_before_copy_or_business_write(mode):
    s,p,app,_,_,_=fixture();background=Background(visible=mode=='visible')
    if mode=='extra_window':background.Windows.items.append(NS(Visible=False))
    app.Workbooks.items.extend([background]*(9 if mode=='over_limit' else 1))
    with pytest.raises(NativeSessionError,match='SESSION_COMPARISON_OTHER_BOOKS'):s.prepare(p,True)
    assert app.copies==0 and all(t.cell.writes==0 for t in s.targets)


@pytest.mark.parametrize('mode',['visible','replace','remove','extra_book','new_window'])
def test_background_change_after_validation_blocks_commit_without_touching_any_target(mode):
    s,p,app,_,_,_=fixture();background=Background();app.Workbooks.items.append(background);s.prepare(p,True);s.verify()
    if mode=='visible':background.view.Visible=True
    elif mode=='replace':app.Workbooks.items[1]=Background()
    elif mode=='remove':app.Workbooks.items.remove(background)
    elif mode=='extra_book':app.Workbooks.items.append(Background())
    else:background.Windows.items=[NS(Visible=False)]
    with pytest.raises(NativeSessionError,match='SESSION_BACKGROUND_BOOKS_CHANGED'):s.commit()
    assert s.write_calls==0 and all(t.cell.writes==0 for t in s.targets)


def test_mid_commit_background_replacement_stops_the_next_setter():
    s,p,app,_,_,_=fixture();background=Background();app.Workbooks.items.append(background);s.prepare(p,True)
    s.targets[0].cell.hook=lambda:app.Workbooks.items.__setitem__(1,Background())
    with pytest.raises(NativeSessionError):s.commit()
    assert [t.cell.writes for t in s.targets]==[1,0,0]


def test_single_target_path_also_takes_a_new_snapshot_instead_of_reusing_parked_copy():
    s,p,app,_,_,_=fixture();p.actions=p.actions[:1];background=Background();app.Workbooks.items.append(background)
    s.prepare(p,True);fresh=s.before_copy
    assert s.commit()['writeCalls']==1 and fresh is not background
    assert s.copy_cell.value==20 and s.cell.value==24
    assert s.discard()['restoreCalls']==1 and s.cell.value==20
    assert background.view.Visible is False and background in app.Workbooks.items


@pytest.mark.parametrize('mode,reason',[
    ('original','original_window_count'),('visible','background_visible'),
    ('numeric_zero','background_visible'),('extra_window','background_window_count'),
    ('over_limit','book_count_limit')])
def test_first_gate_failure_records_exact_reason_without_reading_background_data(mode,reason,caplog):
    import logging
    s,p,app,book,_,_=fixture()
    s.diagnostic_id='8ca5af6c-f513-40e8-935a-8670df065094'
    s.native_binding={'workbookPathHash':'a'*64,'nativePid':123,'nativeWindow':456}
    background=Background(visible=0 if mode=='numeric_zero' else mode=='visible')
    if mode=='original':book.Windows.items.append(NS(Visible=True))
    if mode=='extra_window':background.Windows.items.append(NS(Visible=False))
    app.Workbooks.items.extend([background]*(9 if mode=='over_limit' else 1))
    with caplog.at_level(logging.INFO),pytest.raises(NativeSessionError,match='SESSION_COMPARISON_OTHER_BOOKS'):
        s.prepare(p,True)
    records=[r.message for r in caplog.records if r.message.startswith('wps_book_context_rejected ')]
    assert len(records)==1 and f'reason={reason} ' in records[0]
    assert s.diagnostic_id in records[0] and '"nativePid": 123' in records[0]
    if mode=='numeric_zero':assert '"visibilityType": "int"' in records[0] and '"visibility": 0' in records[0]
    assert app.copies==0 and s.write_calls==0 and all(t.cell.writes==0 for t in s.targets)
    assert '结果' not in records[0] and 'C1' not in records[0]
