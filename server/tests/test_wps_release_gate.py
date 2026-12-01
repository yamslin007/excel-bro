from types import SimpleNamespace
import copy

import pytest

from server.app import wps_native_session as native


def test_native_production_host_gate_matches_full_observed_tuple(monkeypatch):
    config = copy.deepcopy(native.capabilities())
    config['wpsNativeSession']['developmentOnly'] = False
    monkeypatch.setattr(native, 'capabilities', lambda: config)
    host = dict(Version='12.0', Build='29158.0', OperatingSystem='Windows (64-bit) NT 10.0')
    native.verify_native_host_release(SimpleNamespace(**host))
    native.verify_native_host_release(SimpleNamespace(**{**host, 'Build': 29158}))
    for changed in ({'Build': 29159}, {'Build': 29157}, {'Build': '29158.1'}, {'Build': None},
                    {'OperatingSystem': None}, {'OperatingSystem': 'Windows (32-bit) NT 10.0'},
                    {'Version': '12.1.0.29158'}, {'Version': '12.01'}):
        with pytest.raises(native.NativeSessionError, match='SESSION_HOST_VERSION_BLOCKED'):
            native.verify_native_host_release(SimpleNamespace(**{**host, **changed}))
    with pytest.raises(native.NativeSessionError, match='SESSION_HOST_VERSION_BLOCKED'):
        native.verify_native_host_release(SimpleNamespace(Version='12.0'))


def test_native_development_prefix_is_not_a_production_fallback(monkeypatch):
    config = copy.deepcopy(native.capabilities())
    config['wpsNativeSession']['developmentOnly'] = False
    monkeypatch.setattr(native, 'capabilities', lambda: config)
    unknown_build = SimpleNamespace(Version='12.0')
    with pytest.raises(native.NativeSessionError, match='SESSION_HOST_VERSION_BLOCKED'):
        native.verify_native_host_release(unknown_build)
    config['wpsNativeSession']['developmentOnly'] = True
    native.verify_native_host_release(unknown_build)
