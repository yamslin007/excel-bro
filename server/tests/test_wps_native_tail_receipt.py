"""Lost final response: real router/worker queue, memory workbook adapter."""
import asyncio
import sys
import threading
import time
from types import SimpleNamespace
from uuid import uuid4

import pytest
from fastapi import FastAPI
from fastapi.testclient import TestClient
from starlette.websockets import WebSocket

from server.app import wps_native_session
from server.app.capabilities import capability_int
from server.app.wps_native_session import StaSessionWorker
from server.app.wps_native_session_api import create_wps_native_session_router
from server.app.wps_multisheet_session import MultiSheetLiteralSession
from server.tests.test_wps_multisheet_session import Book, Sheet, fixture as memory_workbook

ORIGIN='http://127.0.0.1:3987'
URL='ws://127.0.0.1/api/wps/native-session'
SCOPE={'workbookPathHash':'c'*64,'sheets':[{'name':'结果1','index':1},
    {'name':'结果2','index':2},{'name':'结果3','index':3}]}


def command(ws, operation, **fields):
    ws.send_json({'requestId':str(uuid4()),'operation':operation,**fields})
    return ws.receive_json()


@pytest.fixture
def tail_harness(monkeypatch):
    # No installed COM or host is needed for the queue/transport regression.
    monkeypatch.setitem(sys.modules,'pythoncom',SimpleNamespace(CoInitialize=lambda:None,
        CoUninitialize=lambda:None,PumpWaitingMessages=lambda:None))
    h=SimpleNamespace(workers=[],sessions=[],plans=[],response_ready=threading.Event(),
        release_response=threading.Event(),last_readback=threading.Event(),
        release_readback=threading.Event(),card_opens=0,commit_request=None,loss_at='reply',before_disconnect=None,reuse_book=False)
    class Card:
        def __init__(self,*args):self.expires=time.monotonic()+30
        def open(self,*args):h.card_opens+=1
        def poll(self):return False
        def close(self):pass
    def bind(scope,alive):
        if h.reuse_book and h.sessions:
            previous=h.sessions[0];app,book=previous.application,previous.workbook
            session=MultiSheetLiteralSession(app,book,previous.sheets,lambda a,b:a is b,alive)
            session.component=previous.component;plan=h.plans[0].model_copy(update={'id':'next-task'})
        else:session,plan,app,book,_,_=memory_workbook()
        session.alive=alive;session.native_binding={'workbookPathHash':scope.workbookPathHash}
        app.ActiveWindow=book.Windows.Item(1)
        original_read=session._read_target
        def read(target):
            result=original_read(target)
            if (h.loss_at=='last_readback' and session.write_calls==3 and
                    target is session.targets[2] and session.verified_actions==2):
                h.last_readback.set();assert h.release_readback.wait(5)
            return result
        session._read_target=read
        h.sessions.append(session);h.plans.append(plan)
        return session
    def factory():
        worker=StaSessionWorker(bind,Card if getattr(h,'with_card',True) else None,retain_frozen=True)
        h.workers.append(worker);return worker
    original_send=WebSocket.send_json
    async def send(self,data,*args,**kwargs):
        if data.get('requestId')==h.commit_request and data.get('ok'):
            if h.loss_at=='unread_reply':
                # The transport accepted the response; the old page never
                # consumes it before closing. send_json is not a page ACK.
                result=await original_send(self,data,*args,**kwargs)
                h.response_ready.set()
                return result
            h.response_ready.set()
            while not h.release_response.is_set():await asyncio.sleep(.005)
        return await original_send(self,data,*args,**kwargs)
    monkeypatch.setattr(WebSocket,'send_json',send)
    app=FastAPI();app.include_router(create_wps_native_session_router([ORIGIN],factory))
    h.client=TestClient(app,base_url='http://127.0.0.1',client=('127.0.0.1',50000))
    yield h
    h.release_response.set();h.release_readback.set()
    for worker in h.workers:worker.revoke()
    for worker in h.workers:worker.thread.join(timeout=3)
    assert all(not worker.thread.is_alive() for worker in h.workers)


def lose_final_response(h,loss_at='reply'):
    h.loss_at=loss_at
    with h.client.websocket_connect(URL,headers={'Origin':ORIGIN}) as ws:
        assert command(ws,'authorize',scope=SCOPE)['ok']
        response=command(ws,'prepare',plan=h.plans[0].model_dump(mode='json',exclude_none=True),trustedLiteral=True)
        assert response['ok'];prepared=response['result']
        h.commit_request=str(uuid4())
        ws.send_json({'requestId':h.commit_request,'operation':'commit'})
        assert (h.last_readback if loss_at=='last_readback' else h.response_ready).wait(5)
        if loss_at!='last_readback':
            assert not h.workers[0]._initial_commit
            assert h.sessions[0].state=='verified'
        if h.before_disconnect:h.before_disconnect()
        ws.close()
    h.release_readback.set()
    return prepared,{'workbookPathHash':SCOPE['workbookPathHash'],'executionId':prepared['executionId']}


def wait_pending(ws,lookup):
    until=time.monotonic()+3
    while time.monotonic()<until:
        response=command(ws,'recoveryStatus',recovery=lookup)
        assert response['ok']
        if response['result'].get('state')=='pending':return response['result']
        time.sleep(.01)
    pytest.fail('completed original task was not retained as pending review')


@pytest.mark.parametrize('loss_at',['reply','unread_reply','last_readback'])
def test_completed_tail_reconnects_directly_to_same_review_without_continuing_or_writing(tail_harness,loss_at):
    h=tail_harness;prepared,lookup=lose_final_response(h,loss_at)
    with h.client.websocket_connect(URL,headers={'Origin':ORIGIN}) as ws:
        summary=wait_pending(ws,lookup)
        assert summary['executionId']==prepared['executionId'] and summary['planId']==h.plans[0].id
        assert summary['writeProgress']=={'totalActions':3,'verifiedActions':3,'inFlightActionIndex':None}
        result=command(ws,'attachReview',scope=SCOPE,recovery=lookup,reviewKey=prepared['reviewKey'])
        assert result['ok'] and result['result']['state']=='verified'
        assert result['result']['recoveredPlan']['id']==h.plans[0].id
        assert result['result']['recoveredBefore']['snapshotFingerprint']==prepared['snapshotFingerprint']
        rejected=command(ws,'commit')
        assert not rejected['ok'] and rejected['code']=='SESSION_RECOVERY_REVIEW_ONLY'
        assert command(ws,'inspect')['result']['writeCalls']==3
    assert h.card_opens==0
    assert [t.cell.writes for t in h.sessions[0].targets]==[1,1,1]
    assert [t.cell.value for t in h.sessions[0].targets]==[24,135,99]


@pytest.mark.parametrize('wrong',['key','scope','execution','path'])
@pytest.mark.parametrize('with_card', [True, False], ids=['card-enabled','no-card'])
def test_tail_review_rejects_wrong_capability_without_consuming_the_original(tail_harness,wrong, with_card):
    h=tail_harness;h.with_card=with_card;prepared,lookup=lose_final_response(h)
    with h.client.websocket_connect(URL,headers={'Origin':ORIGIN}) as ws:
        wait_pending(ws,lookup)
        args=dict(scope=SCOPE,recovery=lookup,reviewKey=prepared['reviewKey'])
        if wrong=='key':args['reviewKey']='a'*48 if prepared['reviewKey']!='a'*48 else 'b'*48
        if wrong=='scope':args['scope']={**SCOPE,'sheets':SCOPE['sheets'][:2]}
        if wrong=='execution':args['recovery']={**lookup,'executionId':str(uuid4())}
        if wrong=='path':args['recovery']={**lookup,'workbookPathHash':'d'*64}
        rejected=command(ws,'attachReview',**args)
        assert not rejected['ok'] and rejected['code']=='SESSION_RECOVERY_REVIEW_UNAUTHORIZED'
        accepted=command(ws,'attachReview',scope=SCOPE,recovery=lookup,reviewKey=prepared['reviewKey'])
        assert accepted['ok'] and accepted['result']['writeCalls']==3
    assert [t.cell.writes for t in h.sessions[0].targets]==[1,1,1] and h.card_opens==0


@pytest.mark.parametrize('change',['active_book','active_window','replace_sheet','reopen','result','expire','cancel','receipt_expire'])
@pytest.mark.parametrize('received', [False, True], ids=['tail-receipt-lost', 'review-receipt-received'])
def test_tail_retention_never_bypasses_identity_lifetime_result_or_cancellation(tail_harness,change,received):
    h=tail_harness
    def invalidate():
        session=h.sessions[0];app=session.application
        if change=='active_book':app.ActiveWorkbook=object()
        elif change=='active_window':app.ActiveWindow=object()
        elif change=='replace_sheet':
            replacement=Sheet(session.workbook,'结果3','H12',90)
            session.workbook.Worksheets.items[2]=replacement;h.replacement=replacement
        elif change=='reopen':
            replacement=Book(app,session.workbook.Name)
            replacement.Worksheets.items.append(Sheet(replacement,'结果3','H12',90))
            app.Workbooks.items[0]=replacement;app.ActiveWorkbook=replacement;h.replacement=replacement.Worksheets.items[0]
        elif change=='result':session.targets[2].cell.value=1000
        elif change=='expire':session.expires=time.monotonic()-1
        elif change=='cancel':h.workers[0].revoke()
        elif change=='receipt_expire':h.workers[0]._completed_review_deadline=time.monotonic()-1
    if received:
        with h.client.websocket_connect(URL,headers={'Origin':ORIGIN}) as original:
            assert command(original,'authorize',scope=SCOPE)['ok']
            prepared=command(original,'prepare',plan=h.plans[0].model_dump(mode='json',exclude_none=True),trustedLiteral=True)['result']
            assert command(original,'commit')['result']['writeCalls']==3
            assert command(original,'inspect',reviewReceipt=prepared['executionId'])['ok']
            invalidate()
        lookup={'workbookPathHash':SCOPE['workbookPathHash'],'executionId':prepared['executionId']}
    else:
        h.before_disconnect=invalidate
        prepared,lookup=lose_final_response(h)
    h.workers[0].thread.join(timeout=3)
    assert not h.workers[0].thread.is_alive()
    with h.client.websocket_connect(URL,headers={'Origin':ORIGIN}) as ws:
        assert command(ws,'recoveryStatus',recovery=lookup)['result']['state']=='unavailable'
        assert not command(ws,'attachReview',scope=SCOPE,recovery=lookup,reviewKey=prepared['reviewKey'])['ok']
    assert [t.cell.writes for t in h.sessions[0].targets]==[1,1,1]
    if hasattr(h,'replacement'):assert h.replacement.cell.writes==0
    assert h.card_opens==0


@pytest.mark.parametrize('decision',['confirmed','discarded'])
def test_recovered_tail_settlement_finishes_once_and_allows_the_next_same_book_task(tail_harness,decision):
    h=tail_harness;h.reuse_book=True;prepared,lookup=lose_final_response(h)
    with h.client.websocket_connect(URL,headers={'Origin':ORIGIN}) as ws:
        wait_pending(ws,lookup)
        assert command(ws,'attachReview',scope=SCOPE,recovery=lookup,reviewKey=prepared['reviewKey'])['ok']
        if decision=='discarded':
            for _ in range(2):
                result=command(ws,'discard')
                assert result['ok'] and result['result']['restoreCalls']==3
        finished=command(ws,'finishRecoveryReview',reviewDecision=decision)
        assert finished['ok'] and finished['result']['state']==decision
    assert [t.cell.writes for t in h.sessions[0].targets]==([2,2,2] if decision=='discarded' else [1,1,1])
    assert [t.cell.value for t in h.sessions[0].targets]==([20,130,90] if decision=='discarded' else [24,135,99])
    with h.client.websocket_connect(URL,headers={'Origin':ORIGIN}) as ws:
        assert command(ws,'recoveryStatus',recovery=lookup)['result']['state']==decision
        assert command(ws,'authorize',scope=SCOPE)['ok']
        assert h.sessions[1].workbook is h.sessions[0].workbook


@pytest.mark.parametrize('settlement',['clearMarks','discard'])
def test_normal_review_settlement_does_not_leave_a_recovery_blocker(tail_harness,settlement):
    h=tail_harness;h.reuse_book=True
    with h.client.websocket_connect(URL,headers={'Origin':ORIGIN}) as ws:
        assert command(ws,'authorize',scope=SCOPE)['ok']
        prepared=command(ws,'prepare',plan=h.plans[0].model_dump(mode='json',exclude_none=True),trustedLiteral=True)['result']
        assert command(ws,'commit')['result']['writeCalls']==3
        assert command(ws,settlement)['ok']
        assert h.workers[0]._completed_review_deadline is None
    h.workers[0].thread.join(timeout=3)
    assert not h.workers[0].thread.is_alive()
    with h.client.websocket_connect(URL,headers={'Origin':ORIGIN}) as ws:
        lookup={'workbookPathHash':SCOPE['workbookPathHash'],'executionId':prepared['executionId']}
        assert command(ws,'recoveryStatus',recovery=lookup)['result']['state']=='unavailable'
        assert command(ws,'authorize',scope=SCOPE)['ok']
        assert h.sessions[1].workbook is h.sessions[0].workbook


def test_prepared_but_never_committed_task_is_not_retained_for_execution(tail_harness):
    h=tail_harness
    with h.client.websocket_connect(URL,headers={'Origin':ORIGIN}) as ws:
        assert command(ws,'authorize',scope=SCOPE)['ok']
        prepared=command(ws,'prepare',plan=h.plans[0].model_dump(mode='json',exclude_none=True),trustedLiteral=True)['result']
    h.workers[0].thread.join(timeout=3)
    assert not h.workers[0].thread.is_alive() and h.sessions[0].write_calls==0


@pytest.mark.parametrize('received', [False, True], ids=['tail-receipt-lost', 'review-receipt-received'])
@pytest.mark.parametrize('with_card', [True, False], ids=['card-enabled','no-card'])
def test_tail_review_deadline_is_not_extended_by_status_reads(tail_harness, monkeypatch, received, with_card):
    current = time.monotonic()
    monkeypatch.setattr(wps_native_session, 'time', SimpleNamespace(monotonic=lambda: current, perf_counter=time.perf_counter))
    h = tail_harness;h.with_card=with_card
    if received:
        with h.client.websocket_connect(URL, headers={'Origin': ORIGIN}) as original:
            assert command(original, 'authorize', scope=SCOPE)['ok']
            prepared = command(original, 'prepare', plan=h.plans[0].model_dump(mode='json', exclude_none=True),
                               trustedLiteral=True)['result']
            assert command(original, 'commit')['result']['writeCalls'] == 3
            assert command(original, 'inspect', reviewReceipt=prepared['executionId'])['ok']
        lookup = {'workbookPathHash': SCOPE['workbookPathHash'], 'executionId': prepared['executionId']}
    else:
        prepared, lookup = lose_final_response(h)
    deadline=h.workers[0]._completed_review_deadline
    with h.client.websocket_connect(URL,headers={'Origin':ORIGIN}) as ws:
        wait_pending(ws,lookup)
        current = deadline - 1
        for _ in range(2):assert command(ws,'recoveryStatus',recovery=lookup)['result']['state']=='pending'
        assert h.workers[0]._review_deadline==deadline
        current = deadline
        rejected=command(ws,'attachReview',scope=SCOPE,recovery=lookup,reviewKey=prepared['reviewKey'])
        assert not rejected['ok'] and rejected['code']=='SESSION_EXPIRED'
    assert [t.cell.writes for t in h.sessions[0].targets]==[1,1,1]


def test_original_page_review_receipt_keeps_retention_until_explicit_settlement(tail_harness):
    h=tail_harness;h.reuse_book=True
    with h.client.websocket_connect(URL,headers={'Origin':ORIGIN}) as ws:
        assert command(ws,'authorize',scope=SCOPE)['ok']
        prepared=command(ws,'prepare',plan=h.plans[0].model_dump(mode='json',exclude_none=True),trustedLiteral=True)['result']
        assert command(ws,'commit')['result']['writeCalls']==3
        # A plain read, and send_json's return, are not a usable-review receipt.
        assert command(ws,'inspect')['result']['writeCalls']==3
        assert h.workers[0]._completed_review_deadline is not None
        rejected=command(ws,'inspect',reviewReceipt=str(uuid4()))
        assert not rejected['ok'] and rejected['code']=='SESSION_RECOVERY_REVIEW_UNAUTHORIZED'
        assert h.workers[0]._completed_review_deadline is not None
        for _ in range(2):
            received=command(ws,'inspect',reviewReceipt=prepared['executionId'])
            assert received['ok'] and received['result']['reviewReceipt']==prepared['executionId']
        deadline = h.workers[0]._completed_review_deadline
        assert deadline is not None and h.workers[0].review_key == prepared['reviewKey']
        assert command(ws,'commit')['result']['writeCalls']==3
        assert h.workers[0]._completed_review_deadline == deadline  # Duplicate commit must not renew retention.
        assert command(ws, 'clearMarks')['ok']
        assert h.workers[0]._completed_review_deadline is None and h.workers[0].review_key is None
    h.workers[0].thread.join(timeout=3)
    assert not h.workers[0].thread.is_alive()
    with h.client.websocket_connect(URL,headers={'Origin':ORIGIN}) as ws:
        lookup={'workbookPathHash':SCOPE['workbookPathHash'],'executionId':prepared['executionId']}
        assert command(ws,'recoveryStatus',recovery=lookup)['result']['state']=='unavailable'
        assert command(ws,'authorize',scope=SCOPE)['ok']
        assert h.sessions[1].workbook is h.sessions[0].workbook
    assert [t.cell.writes for t in h.sessions[0].targets]==[1,1,1]


def test_review_receipt_is_not_an_authorization_or_an_execution_command(tail_harness):
    h=tail_harness
    with h.client.websocket_connect(URL,headers={'Origin':ORIGIN}) as ws:
        denied=command(ws,'inspect',reviewReceipt=str(uuid4()))
        assert not denied['ok'] and denied['code']=='SESSION_NOT_AUTHORIZED'
        assert command(ws,'authorize',scope=SCOPE)['ok']
        prepared=command(ws,'prepare',plan=h.plans[0].model_dump(mode='json',exclude_none=True),trustedLiteral=True)['result']
        denied=command(ws,'inspect',reviewReceipt=prepared['executionId'])
        assert not denied['ok'] and denied['code']=='SESSION_RECOVERY_REVIEW_UNAUTHORIZED'
    assert h.sessions[0].write_calls==0


def test_same_book_authorize_cannot_revoke_a_completed_tail_awaiting_page_receipt(tail_harness):
    h=tail_harness;h.reuse_book=True
    with h.client.websocket_connect(URL,headers={'Origin':ORIGIN}) as original:
        assert command(original,'authorize',scope=SCOPE)['ok']
        prepared=command(original,'prepare',plan=h.plans[0].model_dump(mode='json',exclude_none=True),trustedLiteral=True)['result']
        h.commit_request=str(uuid4());original.send_json({'requestId':h.commit_request,'operation':'commit'})
        assert h.response_ready.wait(5) and not h.workers[0]._initial_commit
        with h.client.websocket_connect(URL,headers={'Origin':ORIGIN}) as other:
            rejected=command(other,'authorize',scope=SCOPE)
            assert not rejected['ok'] and rejected['code']=='SESSION_RECOVERY_PENDING'
            assert h.workers[0].alive.is_set() and h.workers[0].page.is_set()
            assert h.workers[0].review_key==prepared['reviewKey']
            assert len(h.sessions)==1
        original.close()
    with h.client.websocket_connect(URL,headers={'Origin':ORIGIN}) as fresh:
        lookup={'workbookPathHash':SCOPE['workbookPathHash'],'executionId':prepared['executionId']}
        wait_pending(fresh,lookup)
        assert command(fresh,'attachReview',scope=SCOPE,recovery=lookup,reviewKey=prepared['reviewKey'])['ok']
    assert [t.cell.writes for t in h.sessions[0].targets]==[1,1,1]


@pytest.mark.parametrize('release',['clearMarks','discard','expired'])
def test_same_book_next_task_is_allowed_immediately_while_old_page_is_still_open(tail_harness,release):
    h=tail_harness;h.reuse_book=True
    with h.client.websocket_connect(URL,headers={'Origin':ORIGIN}) as original:
        assert command(original,'authorize',scope=SCOPE)['ok']
        prepared=command(original,'prepare',plan=h.plans[0].model_dump(mode='json',exclude_none=True),trustedLiteral=True)['result']
        assert command(original,'commit')['result']['writeCalls']==3
        if release=='expired':h.workers[0]._completed_review_deadline=time.monotonic()-1
        else:assert command(original,release)['ok']
        with h.client.websocket_connect(URL,headers={'Origin':ORIGIN}) as fresh:
            assert command(fresh,'authorize',scope=SCOPE)['ok']
            assert h.sessions[1].workbook is h.sessions[0].workbook
            assert not h.workers[0].alive.is_set()
    assert h.sessions[0].write_calls==3


@pytest.mark.parametrize('decision',['confirmed','discarded'])
@pytest.mark.parametrize('with_card', [True, False], ids=['card-enabled','no-card'])
def test_delayed_native_settlement_finishes_once_and_allows_the_next_same_book_task(
    tail_harness, monkeypatch, decision, with_card,
):
    current = time.monotonic()
    monkeypatch.setattr(wps_native_session, 'time', SimpleNamespace(
        monotonic=lambda: current, perf_counter=time.perf_counter))
    h = tail_harness;h.with_card=with_card
    h.reuse_book = True
    review_start = current
    with h.client.websocket_connect(URL, headers={'Origin': ORIGIN}) as original:
        assert command(original, 'authorize', scope=SCOPE)['ok']
        prepared = command(original, 'prepare', plan=h.plans[0].model_dump(mode='json', exclude_none=True),
                           trustedLiteral=True)['result']
        owner = h.workers[0]
        before_copy = h.sessions[0].before_copy
        before_rows = [target.copy_cell.value for target in h.sessions[0].targets]
        assert command(original, 'commit')['result']['writeCalls'] == 3
        deadline = owner._completed_review_deadline
        for _ in range(2):
            reply = command(original, 'inspect', reviewReceipt=prepared['executionId'])
            assert reply['ok'] and reply['result']['reviewReceipt'] == prepared['executionId']
            assert owner._completed_review_deadline == deadline
        current += 120
        with h.client.websocket_connect(URL, headers={'Origin': ORIGIN}) as unrelated:
            new_task = command(unrelated, 'authorize', scope=SCOPE)
            assert not new_task['ok'] and new_task['code'] == 'SESSION_RECOVERY_PENDING'
    lookup = {'workbookPathHash': SCOPE['workbookPathHash'], 'executionId': prepared['executionId']}
    with h.client.websocket_connect(URL,headers={'Origin':ORIGIN}) as ws:
        pending=wait_pending(ws,lookup)
        assert pending['resumeEntryAvailable'] is False
        # A second ordinary pane gets progress only, never write or settlement authority.
        with h.client.websocket_connect(URL,headers={'Origin':ORIGIN}) as reader:
            status=command(reader,'recoveryStatus',recovery=lookup)['result']
            assert status['executionId']==prepared['executionId'] and status['resumeEntryAvailable'] is False
            for operation in ('commit','inspect','discard'):
                refused=command(reader,operation)
                assert not refused['ok'] and refused['code']=='SESSION_NOT_AUTHORIZED'
        assert h.sessions[0].write_calls==3 and h.sessions[0].restore_calls==0
        assert h.card_opens==0
        owner = h.workers[0]
        deadline = owner._review_deadline
        window = capability_int('wpsNativeSession', 'recoveryReviewSeconds')
        assert window == 300 and deadline == review_start + window
        current = deadline - window + capability_int('wpsNativeSession', 'recoveryCardSeconds') + 1
        wrong_scope = {**SCOPE, 'sheets': SCOPE['sheets'][:-1]}
        refused = command(ws,'attachReview',scope=wrong_scope,recovery=lookup,reviewKey=prepared['reviewKey'])
        assert not refused['ok'] and refused['code'] == 'SESSION_RECOVERY_REVIEW_UNAUTHORIZED'
        attached = command(ws,'attachReview',scope=SCOPE,recovery=lookup,reviewKey=prepared['reviewKey'])
        assert attached['ok']
        assert attached['result']['recoveredPlan']['id'] == h.plans[0].id
        assert attached['result']['recoveredBefore'] == {
            key: value for key, value in prepared.items() if key not in ('executionId', 'reviewKey', 'withdrawalKey')
        }
        assert h.sessions[0].before_copy is before_copy
        assert h.sessions[0].application.copies == 1
        assert [target.copy_cell.value for target in h.sessions[0].targets] == before_rows == [20, 130, 90]
        assert attached['result']['writeCalls'] == 3
        current = deadline - 1
        assert command(ws,'inspect')['result']['writeCalls'] == 3
        assert owner._review_deadline == deadline
        if decision=='discarded':
            for _ in range(2):
                result=command(ws,'discard')
                assert result['ok'] and result['result']['restoreCalls']==3
        finished=command(ws,'finishRecoveryReview',reviewDecision=decision)
        assert finished['ok'] and finished['result']['state']==decision
    assert [t.cell.writes for t in h.sessions[0].targets]==([2,2,2] if decision=='discarded' else [1,1,1])
    assert [t.cell.value for t in h.sessions[0].targets]==([20,130,90] if decision=='discarded' else [24,135,99])
    control = h.sessions[0].workbook.Worksheets.Item(4).cell
    assert control.value == 999 and control.writes == 0
    with h.client.websocket_connect(URL,headers={'Origin':ORIGIN}) as ws:
        assert command(ws,'recoveryStatus',recovery=lookup)['result']['state']==decision
        assert command(ws,'authorize',scope=SCOPE)['ok']
        assert h.sessions[1].workbook is h.sessions[0].workbook


@pytest.mark.parametrize('decision', ['confirmed', 'discarded'])
@pytest.mark.parametrize('calculated', [False, True], ids=['literal-1cell', 'calculated-1cell'])
def test_single_cell_completed_review_survives_taskpane_close_with_unchanged_300s_deadline(
    monkeypatch, decision, calculated,
):
    from server.app.calculated_evidence import input_fingerprint
    from server.app.local_results import local_results
    from server.app.models import AnalysisPlan, DataToolResult, PlanRequest
    from server.app.result_plan import compile_result_plan

    monkeypatch.setitem(sys.modules, 'pythoncom', SimpleNamespace(
        CoInitialize=lambda: None, CoUninitialize=lambda: None, PumpWaitingMessages=lambda: None))
    current = time.monotonic()
    monkeypatch.setattr(wps_native_session, 'time', SimpleNamespace(
        monotonic=lambda: current, perf_counter=time.perf_counter))

    from server.tests.test_wps_panel_comparison import Collection
    app_ref = SimpleNamespace(copies=0, Workbooks=Collection(), ScreenUpdating=True, Windows=SimpleNamespace(
        CompareSideBySideWith=lambda _name: True, BreakSideBySide=lambda: True, SyncScrollingSideBySide=False))
    book = Book(app_ref, 'SingleCloseReopen.xlsx')
    book.FullName = 'C:/SingleCloseReopen.xlsx'
    app_ref.Workbooks.items.append(book)
    initial_val = 1 if decision == 'confirmed' else 11
    target_val = 8 if decision == 'confirmed' else 19
    target_sheet = Sheet(book, 'Sheet1', 'B2', initial_val)
    target_sheet.Range = lambda addr: (target_sheet.cell if addr in ('B2', 'B2:B2') else (_ for _ in ()).throw(AssertionError(addr)))
    source_sheet = Sheet(book, 'Source', 'A2', 7)
    source_sheet.Range = lambda _addr: SimpleNamespace(Value2=[[7], [11], [13]])
    control_sheet = Sheet(book, '对照', 'A1', 999)
    book.Worksheets.items.extend([target_sheet, source_sheet, control_sheet])
    app_ref.ActiveWorkbook = book
    app_ref.ActiveWindow = book.Windows.Item(1)

    sessions = []
    workers = []
    single_scope = {
        'workbookPathHash': 'e' * 64,
        'sheets': [{'name': 'Sheet1', 'index': 1}] + ([{'name': 'Source', 'index': 2}] if calculated else []),
    }

    def bind(scope, alive):
        sheets = {'Sheet1': target_sheet}
        if calculated:
            sheets['Source'] = source_sheet
        s = MultiSheetLiteralSession(app_ref, book, sheets, lambda a, b: a is b, alive)
        s.native_binding = {'workbookPathHash': scope.workbookPathHash}
        sessions.append(s)
        return s

    from server.app import wps_native_session_api
    monkeypatch.delenv('EXCEL_BRO_WPS_RECOVERY_CARD', raising=False)
    monkeypatch.delenv('EXCEL_BRO_WPS_RETAIN_FROZEN', raising=False)
    monkeypatch.setattr(wps_native_session_api, 'bind_native_scope', bind)
    # Also verify default router factory (no worker_factory override) retains completed reviews!
    orig_init = StaSessionWorker.__init__
    def tracked_init(self, *a, **kw):
        orig_init(self, *a, **kw)
        workers.append(self)
    monkeypatch.setattr(StaSessionWorker, '__init__', tracked_init)

    if calculated:
        task_id = f'turn-single-{decision}'
        data = DataToolResult.model_validate({
            'requestId': 'req-1', 'title': 'calc', 'headers': ['v'], 'rows': [[target_val]],
            'sourceSheets': ['Source'], 'scannedRows': 3, 'complete': True, 'calculation': 'sum', 'warnings': [],
        })
        item = local_results.register(task_id, data, None)
        local_results.bind(task_id=task_id, host_id='wps-et', workbook_name='SingleCloseReopen.xlsx',
                           workbook_identity='wps-path:c:/singleclosereopen.xlsx',
                           authorized_key='Sheet1,Source', source_fingerprint=None)
        item.calculation_sources = [{'sheetName': 'Source', 'range': 'A2:A4',
                                     'valueFingerprint': input_fingerprint([[7], [11], [13]])}]
        req = PlanRequest.model_validate({
            'prompt': 'calc', 'hostId': 'wps-et',
            'workbook': {'name': 'SingleCloseReopen.xlsx', 'capturedAt': '2026-11-29T00:00:00Z',
                         'activeWorksheet': 'Sheet1',
                         'worksheets': [{'name': 'Sheet1', 'usedRange': 'A1:B2', 'rowCount': 2, 'columnCount': 2, 'headers': []},
                                        {'name': 'Source', 'usedRange': 'A1:A4', 'rowCount': 4, 'columnCount': 1, 'headers': []}]},
        })
        plan = compile_result_plan(item, req, target_sheet='Sheet1', target_range='B2', include_header=False)
        orig_copy = target_sheet.Copy
        def copy_with_range(before=None, after=None):
            orig_copy(before, after)
            cp_sheet = app_ref.Workbooks.items[-1].Worksheets.items[-1]
            cp_sheet.Range = lambda addr, cs=cp_sheet: (cs.cell if addr in ('B2', 'B2:B2') else (_ for _ in ()).throw(AssertionError(addr)))
        target_sheet.Copy = copy_with_range
    else:
        task_id = None
        plan = AnalysisPlan(id=f'plan-single-{decision}', title='single', summary='single',
                            actions=[{'type': 'writeValues', 'sheet': 'Sheet1', 'range': 'B2', 'values': [[target_val]]}])

    fastapi_app = FastAPI()
    fastapi_app.include_router(create_wps_native_session_router([ORIGIN]))
    client = TestClient(fastapi_app, base_url='http://127.0.0.1', client=('127.0.0.1', 50000))
    review_start = current
    try:
        with client.websocket_connect(URL, headers={'Origin': ORIGIN}) as original:
            assert command(original, 'authorize', scope=single_scope)['ok']
            if calculated:
                prep = command(original, 'prepareCalculated',
                               plan=plan.model_dump(mode='json', exclude_none=True), taskId=task_id)
            else:
                prep = command(original, 'prepare',
                               plan=plan.model_dump(mode='json', exclude_none=True), trustedLiteral=True)
            assert prep['ok']
            prepared = prep['result']
            assert 'executionId' in prepared and 'reviewKey' in prepared
            committed = command(original, 'commit')
            assert committed['ok'] and committed['result']['writeCalls'] == 1
            assert command(original, 'inspect', reviewReceipt=prepared['executionId'])['ok']
            deadline_before_close = workers[0]._completed_review_deadline
            assert deadline_before_close == review_start + 300
            current += 45
        # Original TaskPane closed via × -> new TaskPane connects from Ribbon within 300s window.
        lookup = {'workbookPathHash': single_scope['workbookPathHash'], 'executionId': prepared['executionId']}
        with client.websocket_connect(URL, headers={'Origin': ORIGIN}) as reopened:
            pending = wait_pending(reopened, lookup)
            assert pending['executionId'] == prepared['executionId']
            assert pending['planId'] == plan.id
            assert pending['writeCalls'] == 1
            assert workers[0]._review_deadline == deadline_before_close == review_start + 300
            attached = command(reopened, 'attachReview', scope=single_scope, recovery=lookup, reviewKey=prepared['reviewKey'])
            assert attached['ok']
            assert attached['result']['writeCalls'] == 1
            assert attached['result']['recoveredPlan']['id'] == plan.id
            assert attached['result']['recoveredBefore']['beforeValue'] == initial_val
            assert workers[0]._review_deadline == deadline_before_close
            if decision == 'discarded':
                restored = command(reopened, 'discard')
                assert restored['ok'] and restored['result']['restoreCalls'] == 1
            finished = command(reopened, 'finishRecoveryReview', reviewDecision=decision)
            assert finished['ok'] and finished['result']['state'] == decision

        assert target_sheet.cell.value == (target_val if decision == 'confirmed' else initial_val)
        assert target_sheet.cell.writes == (1 if decision == 'confirmed' else 2)
        assert sessions[0].write_calls == 1
        assert sessions[0].restore_calls == (0 if decision == 'confirmed' else 1)
        assert control_sheet.cell.value == 999 and control_sheet.cell.writes == 0
    finally:
        if task_id:
            local_results.release(task_id)
        for w in workers:
            w.revoke()
        for w in workers:
            w.thread.join(timeout=3)


@pytest.mark.parametrize(
    'card_env,retain_env,expected_retain,expected_card',
    [
        (None, None, True, False),
        ('1', None, True, True),
        ('1', '1', True, True),
        ('1', '0', False, False),
        (None, '0', False, False),
    ],
)
def test_wps_retention_switch_precedence_including_both_card_and_retain_zero(
    monkeypatch, card_env, retain_env, expected_retain, expected_card,
):
    from server.app import wps_native_session_api
    from server.app.wps_recovery_card import WpsRecoveryCard

    env = {}
    if card_env is not None:
        env['EXCEL_BRO_WPS_RECOVERY_CARD'] = card_env
    if retain_env is not None:
        env['EXCEL_BRO_WPS_RETAIN_FROZEN'] = retain_env
    retain, factory = wps_native_session_api.resolve_wps_retention_flags(env=env, platform_name='nt')
    assert retain is expected_retain
    assert (factory is WpsRecoveryCard) is expected_card

    if card_env == '1' and retain_env == '0':
        # Verify end-to-end router behavior when BOTH EXCEL_BRO_WPS_RECOVERY_CARD=1 (daily config)
        # AND EXCEL_BRO_WPS_RETAIN_FROZEN=0 are set: retention MUST stay disabled!
        monkeypatch.setitem(sys.modules, 'pythoncom', SimpleNamespace(
            CoInitialize=lambda: None, CoUninitialize=lambda: None, PumpWaitingMessages=lambda: None))
        monkeypatch.setenv('EXCEL_BRO_WPS_RECOVERY_CARD', '1')
        monkeypatch.setenv('EXCEL_BRO_WPS_RETAIN_FROZEN', '0')
        sessions = []
        workers = []
        def bind(scope, alive):
            s, plan, app_obj, book, _, _ = memory_workbook()
            s.alive = alive
            s.native_binding = {'workbookPathHash': scope.workbookPathHash}
            app_obj.ActiveWindow = book.Windows.Item(1)
            sessions.append((s, plan))
            return s
        monkeypatch.setattr(wps_native_session_api, 'bind_native_scope', bind)
        orig_init = StaSessionWorker.__init__
        def tracked_init(self, *a, **kw):
            orig_init(self, *a, **kw)
            workers.append(self)
        monkeypatch.setattr(StaSessionWorker, '__init__', tracked_init)

        fastapi_app = FastAPI()
        fastapi_app.include_router(create_wps_native_session_router([ORIGIN]))
        client = TestClient(fastapi_app, base_url='http://127.0.0.1', client=('127.0.0.1', 50000))
        try:
            with client.websocket_connect(URL, headers={'Origin': ORIGIN}) as ws:
                assert command(ws, 'authorize', scope=SCOPE)['ok']
                assert workers[0].retain_frozen is False
                assert workers[0].recovery_card_factory is None
                plan = sessions[0][1]
                prep = command(ws, 'prepare', plan=plan.model_dump(mode='json', exclude_none=True), trustedLiteral=True)
                assert prep['ok']
                assert 'executionId' not in prep['result']
                assert 'reviewKey' not in prep['result']
                committed = command(ws, 'commit')
                assert committed['ok'] and committed['result']['writeCalls'] == 3
            workers[0].thread.join(timeout=3)
            assert not workers[0].thread.is_alive()
            assert not workers[0]._retained
            with client.websocket_connect(URL, headers={'Origin': ORIGIN}) as ws2:
                lookup = {'workbookPathHash': SCOPE['workbookPathHash'], 'executionId': str(uuid4())}
                assert command(ws2, 'recoveryStatus', recovery=lookup)['result']['state'] == 'unavailable'
        finally:
            for w in workers:
                w.revoke()
            for w in workers:
                w.thread.join(timeout=3)

