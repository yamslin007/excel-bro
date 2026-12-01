"""保留冻结任务 ≠ 显示原生卡：没有卡工厂时，冻结的 2/3 任务仍然保留。

这一组用例盯的是拆开之后**各自**的责任：

- 保留（`retain_frozen`）：由 `disconnect()` 在断页那一刻决定一次，之后由 `_retained` 记住；
  判据只有既有截止时间，不读 `recovery_card_factory`。
- 核验：原簿、原窗口、已授权工作表的写边界，有没有卡都走 `_verify_frozen_recovery`。
- 续写入口：**仍然只有卡那一个**。没有卡就没有 `_poll_recovery`，因此也没有第二个触发器 ——
  拿到 executionId 的上下文不能凭它续写。
"""
import sys
import threading
import time
from types import SimpleNamespace
from uuid import uuid4

import pytest
from fastapi import FastAPI
from fastapi.testclient import TestClient

from server.app.wps_native_session import StaSessionWorker
from server.app.wps_native_session_api import create_wps_native_session_router
from server.app.wps_multisheet_session import MultiSheetLiteralSession
from server.tests.test_wps_multisheet_session import fixture as memory_workbook

ORIGIN = 'http://127.0.0.1:3987'
URL = 'ws://127.0.0.1/api/wps/native-session'
SCOPE = {'workbookPathHash': 'c' * 64,
         'sheets': [{'name': '结果1', 'index': 1}, {'name': '结果2', 'index': 2},
                    {'name': '结果3', 'index': 3}]}


def command(ws, operation, **fields):
    ws.send_json({'requestId': str(uuid4()), 'operation': operation, **fields})
    return ws.receive_json()


@pytest.fixture
def harness(monkeypatch):
    """真实路由 + 真实 worker 队列 + 内存簿；卡工厂为 None（这是本轮的重点）。"""
    monkeypatch.setitem(sys.modules, 'pythoncom', SimpleNamespace(
        CoInitialize=lambda: None, CoUninitialize=lambda: None, PumpWaitingMessages=lambda: None))
    h = SimpleNamespace(workers=[], sessions=[], plans=[], second_done=threading.Event(),
                        release_second=threading.Event(), card_pressed=threading.Event(), retain=True)
    state = {'card_opens': 0, 'card_expires_in': 30}

    class Card:  # 只给"有卡"那一支对照用
        def __init__(self, *args):
            self.expires = time.monotonic() + state['card_expires_in']

        def open(self, *args):
            state['card_opens'] += 1

        def poll(self):
            return h.card_pressed.is_set()

        def close(self):
            pass

    def bind(scope, alive):
        session, plan, app, book, _, _ = memory_workbook()
        session.alive = alive
        session.native_binding = {'workbookPathHash': scope.workbookPathHash}
        app.ActiveWindow = book.Windows.Item(1)
        original_read = session._read_target

        def read(target):
            result = original_read(target)
            # 第二格回读完之后、第三格 setter 之前停住：这才是"只写了两格"的 2/3。
            # （`verified_actions` 是回读之后才加一的，所以判据读 `write_calls`。）
            if session.write_calls == 2 and target is session.targets[1]:
                h.second_done.set()
                assert h.release_second.wait(10)
            return result

        session._read_target = read
        h.sessions.append(session)
        h.plans.append(plan)
        return session

    def factory():
        worker = StaSessionWorker(bind, Card if h.retain == 'card' else None,
                                  retain_frozen=h.retain is not False)
        h.workers.append(worker)
        return worker

    app = FastAPI()
    app.include_router(create_wps_native_session_router([ORIGIN], factory))
    h.client = TestClient(app, base_url='http://127.0.0.1', client=('127.0.0.1', 50000))
    h.card_opens = lambda: state['card_opens']
    h.card_expires_in = lambda seconds: state.__setitem__('card_expires_in', seconds)
    yield h
    h.release_second.set()
    for worker in h.workers:
        worker.revoke()
    for worker in h.workers:
        worker.thread.join(timeout=3)
    assert all(not worker.thread.is_alive() for worker in h.workers)


def break_page_at_two_of_three(h):
    """既有断页方法：commit 在飞时关掉页面 —— 第三格 setter 之前页面就没了。"""
    with h.client.websocket_connect(URL, headers={'Origin': ORIGIN}) as ws:
        assert command(ws, 'authorize', scope=SCOPE)['ok']
        prepared = command(ws, 'prepare', plan=h.plans[0].model_dump(mode='json', exclude_none=True),
                           trustedLiteral=True)['result']
        ws.send_json({'requestId': str(uuid4()), 'operation': 'commit'})
        assert h.second_done.wait(5)
        ws.close()                      # 断页
    h.release_second.set()
    return prepared


def wait_state(worker, want, seconds=5):
    until = time.monotonic() + seconds
    while time.monotonic() < until:
        status = worker.recovery_status or {}
        if status.get('state') == want:
            return status
        time.sleep(0.01)
    pytest.fail(f'recovery status never became {want}: {worker.recovery_status}')


def wait_frozen(session, seconds=5):
    until = time.monotonic() + seconds
    while time.monotonic() < until:
        if session.state == 'frozen':
            return
        time.sleep(0.01)
    pytest.fail(f'session never froze: {session.state}')


def test_two_of_three_is_retained_without_any_card_factory(harness):
    h = harness
    prepared = break_page_at_two_of_three(h)
    worker, session = h.workers[0], h.sessions[0]

    assert worker.alive.is_set() and worker._retained is True   # 保留与卡无关
    wait_frozen(session)
    assert session.verified_actions == 2 and session.write_calls == 2
    assert h.card_opens() == 0                                  # 没有卡，也不该有卡
    status = wait_state(worker, 'waiting_native')
    assert status['executionId'] == prepared['executionId']
    assert status['writeProgress'] == {'totalActions': 3, 'verifiedActions': 2,
                                       'inFlightActionIndex': None}
    # 服务端要明确说"本次没有续写入口"：面板不许自己猜要不要叫用户去点卡。
    assert status['resumeEntryAvailable'] is False
    # 第三格没被写过：值仍是 90（前两格 24 / 135）
    assert [target.cell.value for target in session.targets] == [24, 135, 90]
    assert [target.cell.writes for target in session.targets] == [1, 1, 0]


def test_retained_frozen_task_blocks_a_second_authorize_for_the_same_book(harness):
    """第二个窗格不该、也不能再为同一本簿 authorize —— 由服务端挡住。"""
    h = harness
    break_page_at_two_of_three(h)
    with h.client.websocket_connect(URL, headers={'Origin': ORIGIN}) as other:
        rejected = command(other, 'authorize', scope=SCOPE)
        assert not rejected['ok'] and rejected['code'] == 'SESSION_RECOVERY_PENDING'
    assert len(h.sessions) == 1
    assert h.workers[0].alive.is_set()


def test_no_card_means_no_second_way_to_resume(harness):
    """没有卡就没有续写触发器：拿到 executionId 也不能续写、不能装成审阅。"""
    h = harness
    prepared = break_page_at_two_of_three(h)
    lookup = {'workbookPathHash': SCOPE['workbookPathHash'], 'executionId': prepared['executionId']}
    with h.client.websocket_connect(URL, headers={'Origin': ORIGIN}) as ws:
        assert command(ws, 'recoveryStatus', recovery=lookup)['result']['state'] in ('waiting_native', 'pending')
        for operation in ('commit', 'inspect', 'discard'):
            denied = command(ws, operation)
            assert not denied['ok'] and denied['code'] == 'SESSION_NOT_AUTHORIZED'
        denied = command(ws, 'attachReview', scope=SCOPE, recovery=lookup, reviewKey=prepared['reviewKey'])
        assert not denied['ok'] and denied['code'] == 'SESSION_EXPIRED'
    assert h.sessions[0].write_calls == 2
    assert [target.cell.value for target in h.sessions[0].targets] == [24, 135, 90]


def test_retention_follows_the_existing_card_window(harness):
    """截止时间沿用卡那一档：到点就作废，不因为没画卡而变长。"""
    h = harness
    break_page_at_two_of_three(h)
    worker = h.workers[0]
    wait_state(worker, 'waiting_native')
    assert worker._hold_deadline is not None
    worker._hold_deadline = time.monotonic() - 1
    status = wait_state(worker, 'unavailable')
    assert status['state'] == 'unavailable'
    assert status['resumeEntryAvailable'] is False


def test_retention_keeps_checking_the_original_window_and_authorized_sheets(harness):
    """没卡也要核验：换了窗口（或簿、或授权工作表写边界）就不是同一份现场。

    这条盯的是 `_hold_frozen` 里那次 `_verify_frozen_recovery` —— 去掉它，冻结任务
    会变成"谁都能在任意窗口里被当成可续写的现场"。
    """
    h = harness
    break_page_at_two_of_three(h)
    worker, session = h.workers[0], h.sessions[0]
    wait_state(worker, 'waiting_native')
    session.application.ActiveWindow = SimpleNamespace()   # 原窗口已经不在了
    status = wait_state(worker, 'unavailable')
    assert status['state'] == 'unavailable'


def test_without_the_capability_the_task_is_revoked_as_before(harness):
    """关掉保留开关时行为与今天一致：断页即作废，下一次 authorize 可以重新来。"""
    h = harness
    h.retain = False
    break_page_at_two_of_three(h)
    worker = h.workers[0]
    worker.thread.join(timeout=5)
    assert not worker.thread.is_alive() and worker._retained is False
    with h.client.websocket_connect(URL, headers={'Origin': ORIGIN}) as ws:
        assert command(ws, 'authorize', scope=SCOPE)['ok']
    assert len(h.sessions) == 2


def test_a_card_still_opens_when_a_factory_exists(harness):
    """有卡的那一支不受影响：保留 + 开卡，两条都在。"""
    h = harness
    h.retain = 'card'
    break_page_at_two_of_three(h)
    worker = h.workers[0]
    assert worker._retained is True
    status = wait_state(worker, 'waiting_native')
    until = time.monotonic() + 3
    while h.card_opens() == 0 and time.monotonic() < until:
        time.sleep(0.01)
    assert h.card_opens() == 1
    # 卡在等 ⇒ 这才是有入口的那一档，面板沿用既有指引。
    assert status['resumeEntryAvailable'] is True


def test_a_card_entry_is_withdrawn_from_the_same_status_when_it_expires(harness):
    """入口失效时状态与 `resumeEntryAvailable` 必须一起改。

    否则同一份状态里会同时写着"不可用"和"还有入口"，面板据此给出的指引必然自相矛盾。
    这条盯的是 `_mark_unavailable`：只改 state 的写法在无卡那一支看不出来（本来就是 False），
    必须在"曾经为 True"的这一支上验证。
    """
    h = harness
    h.retain = 'card'
    h.card_expires_in(0.2)
    break_page_at_two_of_three(h)
    worker = h.workers[0]
    assert wait_state(worker, 'waiting_native')['resumeEntryAvailable'] is True
    status = wait_state(worker, 'unavailable')
    assert status['state'] == 'unavailable' and status['resumeEntryAvailable'] is False


def test_status_reports_no_resume_entry_when_nothing_is_retained(harness):
    """查不到任何保留条目时也要回答"有没有入口"：没有。读不到 ≠ 可以续写。"""
    h = harness
    lookup = {'workbookPathHash': SCOPE['workbookPathHash'], 'executionId': str(uuid4())}
    with h.client.websocket_connect(URL, headers={'Origin': ORIGIN}) as ws:
        result = command(ws, 'recoveryStatus', recovery=lookup)['result']
    assert result == {'state': 'unavailable', 'resumeEntryAvailable': False}


def test_removing_a_sheet_stops_only_the_matching_frozen_task(harness):
    h = harness
    h.retain = 'card'
    prepared = break_page_at_two_of_three(h)
    owner, session = h.workers[0], h.sessions[0]
    assert wait_state(owner, 'waiting_native')['resumeEntryAvailable']
    lookup = dict(workbookPathHash=SCOPE['workbookPathHash'], executionId=prepared['executionId'])
    withdrawal = dict(recovery=lookup, withdrawalKey=prepared['withdrawalKey'],
                      remainingSheets=SCOPE['sheets'][:2])
    with h.client.websocket_connect(URL, headers={'Origin': ORIGIN}) as ws:
        assert command(ws, 'withdrawRecovery', **{**withdrawal, 'withdrawalKey': '0' * 64})['code'] == 'SESSION_RECOVERY_WITHDRAW_UNAUTHORIZED'
        other = {**lookup, 'executionId': str(uuid4())}
        assert command(ws, 'withdrawRecovery', **{**withdrawal, 'recovery': other})['result']['state'] == 'inactive'
        reordered = list(reversed(SCOPE['sheets']))
        assert command(ws, 'withdrawRecovery', **{**withdrawal, 'remainingSheets': reordered})['result']['state'] == 'scope_retained'
        assert command(ws, 'recoveryStatus', recovery=lookup)['result']['resumeEntryAvailable']
        receipt = command(ws, 'withdrawRecovery', **withdrawal)['result']
        assert receipt['state'] == 'scope_withdrawn' and receipt['resumeEntryAvailable'] is False
        assert receipt['executionId'] == lookup['executionId'] and receipt['writeProgress']['verifiedActions'] == 2
        h.card_pressed.set()
        owner.thread.join(timeout=3)
        assert not owner.thread.is_alive()
        assert command(ws, 'recoveryStatus', recovery=lookup)['result'] == receipt
        assert command(ws, 'withdrawRecovery', **withdrawal)['result'] == receipt
        assert command(ws, 'authorize', scope=SCOPE)['ok']
        assert command(ws, 'withdrawRecovery', **withdrawal)['result']['state'] == 'inactive'
        assert command(ws, 'prepare', plan=h.plans[-1].model_dump(mode='json', exclude_none=True),
                       trustedLiteral=True)['result']['state'] == 'prepared'
    assert session.write_calls == 2 and session.restore_calls == 0
    assert [target.cell.writes for target in session.targets] == [1, 1, 0]
    assert [target.cell.value for target in session.targets] == [24, 135, 90]
    control = session.workbook.Worksheets.Item(4).cell
    assert control.value == 999 and control.writes == 0


def test_withdrawal_after_the_native_card_finishes_preserves_review(harness):
    h = harness
    h.retain = 'card'
    prepared = break_page_at_two_of_three(h)
    owner, session = h.workers[0], h.sessions[0]
    lookup = dict(workbookPathHash=SCOPE['workbookPathHash'], executionId=prepared['executionId'])
    assert wait_state(owner, 'waiting_native')['resumeEntryAvailable']
    h.card_pressed.set()
    result = wait_state(owner, 'pending')
    with h.client.websocket_connect(URL, headers={'Origin': ORIGIN}) as ws:
        reply = command(ws, 'withdrawRecovery', recovery=lookup, withdrawalKey=prepared['withdrawalKey'],
                        remainingSheets=SCOPE['sheets'][:-1])
        assert reply['result'] == {'state': 'inactive'}
        assert command(ws, 'recoveryStatus', recovery=lookup)['result'] == result
    assert session.write_calls == 3 and session.restore_calls == 0
    assert [target.cell.writes for target in session.targets] == [1, 1, 1]
    assert [target.cell.value for target in session.targets] == [24, 135, 99]
    assert session.workbook.Worksheets.Item(4).cell.writes == 0
