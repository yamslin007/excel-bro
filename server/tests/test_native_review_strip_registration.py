"""登记判据与修复节奏：假登记表 + 假脚本，不碰真实注册表、不起进程。"""
from __future__ import annotations

import pytest

from server.app import native_review_strip_registration as registration


@pytest.fixture(autouse=True)
def _reset():
    registration.reset_attempts()
    yield
    registration.reset_attempts()


@pytest.fixture()
def component(tmp_path):
    path = tmp_path / 'ExcelBro.ReviewStrip.dll'
    path.write_bytes(b'MZ')
    return path


def test_complete_registration_never_runs_the_writer(monkeypatch, component):
    monkeypatch.setattr(registration, 'register_script', lambda: component)
    monkeypatch.setattr(registration, '_winreg', lambda: object())
    monkeypatch.setattr(registration, 'resolve_component', lambda: component)
    monkeypatch.setattr(registration, 'registration_gaps', lambda _component: [])
    calls = []
    monkeypatch.setattr(registration, 'run_register_script', lambda *a, **k: calls.append(a) or {})

    assert registration.ensure_registration()['state'] == 'complete'
    assert calls == []


def test_gaps_are_repaired_through_the_only_writer(monkeypatch, component):
    monkeypatch.setattr(registration, 'register_script', lambda: component)
    monkeypatch.setattr(registration, '_winreg', lambda: object())
    monkeypatch.setattr(registration, 'resolve_component', lambda: component)
    monkeypatch.setattr(registration, 'registration_gaps', lambda _component: ['64:host-key'])
    calls = []

    def fake_run(path, *, ensure=True):
        calls.append((path, ensure))
        return {'Mode': 'ensure', 'State': 'repaired', 'RemainingGaps': []}

    monkeypatch.setattr(registration, 'run_register_script', fake_run)

    result = registration.ensure_registration()
    assert result['state'] == 'repaired'
    assert result['gapsBefore'] == ['64:host-key']
    assert calls == [(component, True)]


def test_repeated_misses_do_not_respawn_the_writer(monkeypatch, component):
    """同一进程 60 秒内只修一次：点一次不成就连点，不该每次都起 PowerShell。"""
    monkeypatch.setattr(registration, 'register_script', lambda: component)
    monkeypatch.setattr(registration, '_winreg', lambda: object())
    monkeypatch.setattr(registration, 'resolve_component', lambda: component)
    monkeypatch.setattr(registration, 'registration_gaps', lambda _component: ['64:host-key'])
    calls = []
    monkeypatch.setattr(registration, 'run_register_script',
                        lambda *a, **k: calls.append(1) or {'state': 'incomplete'})

    now = [100.0]
    assert registration.ensure_registration(clock=lambda: now[0])['state'] == 'incomplete'
    now[0] += registration.RETRY_SECONDS / 2
    assert registration.ensure_registration(clock=lambda: now[0])['state'] == 'throttled'
    assert len(calls) == 1
    now[0] += registration.RETRY_SECONDS
    assert registration.ensure_registration(clock=lambda: now[0])['state'] == 'incomplete'
    assert len(calls) == 2


def test_missing_component_or_script_is_reported_not_guessed(monkeypatch, tmp_path):
    monkeypatch.setattr(registration, 'register_script', lambda: None)
    monkeypatch.setattr(registration, '_winreg', lambda: object())
    assert registration.ensure_registration()['state'] == 'unavailable'

    monkeypatch.setattr(registration, 'register_script', lambda: tmp_path / 'register.ps1')
    monkeypatch.setattr(registration, 'resolve_component', lambda: None)
    assert registration.ensure_registration() == {'state': 'unavailable', 'reason': 'component-missing'}


def test_gap_reading_treats_dangling_codebase_as_missing(monkeypatch, tmp_path):
    """登记项在、但 CodeBase 指向的文件不存在 —— 这就是宿主静默少一项的那种状态。"""
    missing = tmp_path / 'gone.dll'
    codebase = f'file:///{missing.as_posix().lstrip("/")}'

    class FakeWinreg:
        HKEY_CURRENT_USER = 0
        KEY_READ = 0

        class _Key:
            pass

        def OpenKey(self, hive, path, reserved, access):  # noqa: N802 - winreg 名称
            if 'Addins' in path:
                raise OSError(2, 'missing')
            return self._Key()

        def QueryValueEx(self, key, name):  # noqa: N802 - winreg 名称
            return (codebase, 1)

        def CloseKey(self, key):  # noqa: N802 - winreg 名称
            return None

    monkeypatch.setattr(registration, '_winreg', lambda: FakeWinreg())
    gaps = registration.registration_gaps(tmp_path / 'ExcelBro.ReviewStrip.dll')
    # 键在 -> 不报 class 缺失；但 CodeBase 指向不存在的文件 -> 报 codebase 缺口。
    assert '64:host-key' in gaps
    assert not any(':class:' in gap for gap in gaps)
    assert '64:codebase:{18A068D2-FCA2-43DC-BD24-060F9F63E15F}' in gaps
    assert '32:codebase:{47B854FD-87A4-4081-AC26-83DBCC115D76}' in gaps
