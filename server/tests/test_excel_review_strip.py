from dataclasses import replace

import pytest

from server.app.excel_review_strip import ExcelReviewStrip
from server.app.excel_window_layout import ExcelWindowLayout, WindowInfo, WindowKey, WindowLayoutError
from server.app.models import ExcelReviewLayoutPrepareRequest, NativeReviewStripCommand

ORIGIN = 'https://localhost:3000'
ORIGINAL, COPY = WindowKey(10, 50), WindowKey(20, 50)
REQUEST = ExcelReviewLayoutPrepareRequest(workbookPathHash='a' * 64, worksheetNameHash='b' * 64,
                                         copySheetName='EB_' + 'c' * 20, copyIdentityVersion=2)


class Native:
    def __init__(self):
        self.windows = {
            ORIGINAL: WindowInfo(ORIGINAL, REQUEST.workbookPathHash, REQUEST.worksheetNameHash, 'Target', False),
            COPY: WindowInfo(COPY, 'd' * 64, REQUEST.worksheetNameHash, 'Target', True, REQUEST.copySheetName)}
        self.calls = []
        self.state = 'ready'

    def keys(self):
        return list(self.windows)

    def describe(self, key):
        return self.windows.get(key)

    def review_strip(self, action, original, copy, session):
        self.calls.append((action, original.key, copy.key, session))
        return 'closed' if action == 'close' else self.state


def setup():
    native = Native()
    return native, ExcelReviewStrip(ExcelWindowLayout(native))


def test_mount_lease_is_origin_bound_and_close_survives_parked_copy():
    native, manager = setup()
    session = manager.open(REQUEST, ORIGIN)['session']
    with pytest.raises(WindowLayoutError) as error:
        manager.command(session, 'https://other.invalid', 'state')
    assert error.value.code == 'STRIP_SESSION_MISMATCH'
    assert [c[0] for c in native.calls] == ['open']
    native.state = 'exit_requested'
    assert manager.command(session, ORIGIN, 'state')['state'] == 'exit_requested'
    native.windows.pop(COPY)  # Existing suspend path parks the owned copy first.
    assert manager.command(session, ORIGIN, 'close')['state'] == 'closed'
    assert not manager.leases


@pytest.mark.parametrize('change', ['duplicate_original', 'duplicate_copy', 'other_process', 'wrong_nonce'])
def test_unproven_pair_never_mounts(change):
    native, manager = setup()
    if change == 'duplicate_original':
        key = WindowKey(30, 50)
        native.windows[key] = replace(native.windows[ORIGINAL], key=key)
    if change == 'duplicate_copy':
        key = WindowKey(30, 50)
        native.windows[key] = replace(native.windows[COPY], key=key)
    if change == 'other_process':
        native.windows[COPY] = replace(native.windows.pop(COPY), key=WindowKey(20, 99))
        native.windows[WindowKey(20, 99)] = native.windows.pop(COPY)
    if change == 'wrong_nonce':
        native.windows[COPY] = replace(native.windows[COPY], review_copy_id='EB_' + 'e' * 20)
    with pytest.raises(WindowLayoutError):
        manager.open(REQUEST, ORIGIN)
    assert not native.calls


def test_tabs_can_change_but_replaced_copy_cannot_reuse_session():
    native, manager = setup()
    session = manager.open(REQUEST, ORIGIN)['session']
    native.windows[ORIGINAL] = replace(native.windows[ORIGINAL], sheet_hash='f' * 64, sheet_name='Other')
    assert manager.command(session, ORIGIN, 'state')['state'] == 'ready'
    native.windows[COPY] = replace(native.windows[COPY], review_copy_id='EB_' + 'e' * 20)
    with pytest.raises(WindowLayoutError) as error:
        manager.command(session, ORIGIN, 'state')
    assert error.value.code == 'STRIP_OWNER_CHANGED'
    assert [c[0] for c in native.calls] == ['open', 'state']


def test_expired_session_never_calls_native_and_dtos_reject_handles_paths():
    native, manager = setup()
    session = manager.open(REQUEST, ORIGIN)['session']
    manager.clock = lambda: manager.leases[session].expires + 1
    with pytest.raises(WindowLayoutError):
        manager.command(session, ORIGIN, 'state')
    assert [c[0] for c in native.calls] == ['open']
    with pytest.raises(ValueError):
        NativeReviewStripCommand(session=session, hwnd=10)
