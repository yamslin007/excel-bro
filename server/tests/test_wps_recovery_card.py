"""Visibility budget, bounded retention, and same-object resumption guards."""
from types import SimpleNamespace as NS
import time

import pytest

from server.app import wps_recovery_card as module
from server.app.wps_native_session import NativeSessionError, StaSessionWorker
from server.tests.test_wps_multisheet_session import fixture, freeze_after_second_write, Sheet, Book


def card_at(monkeypatch, now=1000):
    clock = [now]
    monkeypatch.setattr(module.time, 'monotonic', lambda: clock[0])
    card = module.WpsRecoveryCard.__new__(module.WpsRecoveryCard)
    card.error = NativeSessionError
    card.expires = now + 600
    card.exposure_ms = 0
    commands = []
    exposure = [0]
    action = [1]
    def send(op, **_):
        commands.append(op)
        return exposure[0] + 1 if op == 5 else action[0]
    card._send = send
    return card, clock, exposure, action, commands


def test_obscured_card_survives_old_deadline_then_consumes_one_real_action(monkeypatch):
    card, clock, exposure, action, commands = card_at(monkeypatch)
    clock[0] += 130  # Actual foreground loss across the former 120s limit.
    assert card.poll() is False
    exposure[0] = 9000
    action[0] = 2
    assert card.poll() is True
    assert commands == [5, 2, 5, 2]


def test_actionable_budget_is_cumulative_and_rejects_even_a_queued_action(monkeypatch):
    card, _, exposure, action, commands = card_at(monkeypatch)
    exposure[0] = 119999
    assert card.poll() is False
    exposure[0] = 120000
    action[0] = 2
    with pytest.raises(NativeSessionError, match='SESSION_RECOVERY_CARD_EXPIRED'):
        card.poll()
    assert commands == [5, 2, 5]  # Expiry cannot consume or execute the intent.


def test_forever_obscured_card_still_has_a_wall_clock_limit(monkeypatch):
    card, clock, _, action, commands = card_at(monkeypatch)
    clock[0] += 600
    action[0] = 2
    with pytest.raises(NativeSessionError, match='SESSION_RECOVERY_CARD_EXPIRED'):
        card.poll()
    assert commands == []


def test_open_never_extends_original_session_lifetime(monkeypatch):
    card, _, _, _, _ = card_at(monkeypatch)
    card._send = lambda *_, **__: 1
    session = NS(expires=1040, targets=[NS(name='one', address='B2')],
                 verified_actions=0, workbook=NS(Name='synthetic.xlsx'))
    card.open(session)
    assert card.expires == 1040


def test_native_counter_reset_or_missing_component_cannot_renew_budget(monkeypatch):
    card, _, exposure, _, _ = card_at(monkeypatch)
    exposure[0] = 7000
    assert not card.poll()
    exposure[0] = 0
    with pytest.raises(NativeSessionError, match='SESSION_RECOVERY_COMPONENT_LOST'):
        card.poll()


@pytest.mark.parametrize('change,code', [('replace','SESSION_SHEET_REPLACED'),
    ('reopen','SESSION_BOOK_REPLACED'), ('expire','SESSION_EXPIRED')])
def test_foreground_return_does_not_bypass_retained_identity_or_session_life(change, code):
    session, plan, app, book, _, alive = fixture()
    freeze_after_second_write(session, plan)
    app.ActiveWindow = session.original_window
    replacement = Sheet(book, '结果3', 'H12', 90)
    if change == 'replace': book.Worksheets.items[2] = replacement
    if change == 'reopen': app.Workbooks.items[0] = Book(app, book.Name)
    if change == 'expire': alive.clear()
    worker = StaSessionWorker.__new__(StaSessionWorker)
    card = NS(expires=time.monotonic()+600, poll=lambda: pytest.fail('must verify identity first'))
    with pytest.raises(NativeSessionError, match=code):
        worker._poll_recovery(session, card)
    assert [target.cell.writes for target in session.targets] == [1,1,0]
    assert replacement.cell.writes == 0


def test_single_native_intent_continues_same_plan_once_and_only_suffix():
    session, plan, app, _, _, alive = fixture()
    freeze_after_second_write(session, plan)
    app.ActiveWindow = session.original_window
    worker = StaSessionWorker.__new__(StaSessionWorker)
    worker.alive, worker.execution_id, worker.diagnostic_id = alive, 'original-execution', 'test'
    card = NS(expires=time.monotonic()+600, poll=lambda: True)
    worker.recovery_card_factory = lambda *_: card
    worker._hold_deadline = card.expires
    assert worker._poll_recovery(session, card) is False
    assert worker.recovery_status['executionId'] == 'original-execution'
    assert worker.recovery_status['planId'] == plan.id
    assert worker.recovery_status['resumeEntryAvailable'] is False
    assert [target.cell.writes for target in session.targets] == [1,1,1]
    assert [target.cell.value for target in session.targets] == [24,135,99]
    worker._poll_recovery(session, card)
    assert [target.cell.writes for target in session.targets] == [1,1,1]
