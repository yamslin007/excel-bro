"""Exercise the native exit sequence with isolated Excel window substitutes."""
from types import SimpleNamespace as NS
from unittest.mock import Mock
from contextlib import nullcontext

import pytest

from server.app.excel_window_layout import WindowInfo, WindowKey, WindowLayoutError, WindowsExcelWindows
from server.app.excel_review_placement import PlacementUnavailable, ReviewPlacement


def fixture(count, linked):
    handles = list(range(10, 10 + count))
    original, copy = (WindowInfo(WindowKey(h, 100), 'source' if h == 10 else '', 'sheet',
                                 'Ledger', h == 11, 'nonce' if h == 11 else '') for h in handles[:2])
    owned = {w.key: w for w in (original, copy)}
    native = WindowsExcelWindows.__new__(WindowsExcelWindows)
    app = NS()
    activated = []
    windows = []
    def activate(w):
        activated.append(w.Hwnd)
        app.ActiveWindow = w
    for h in handles:
        window = NS(Hwnd=h)
        window.Activate = lambda w=window: activate(w)
        windows.append(window)
    pressed = {h:linked for h in handles}
    def unlink():
        pressed[10] = pressed[11] = False
    app.Windows = NS(Count=count, Item=lambda i:windows[i-1], BreakSideBySide=Mock(side_effect=unlink))
    app.CommandBars = NS(GetPressedMso=lambda _:pressed[app.ActiveWindow.Hwnd])
    app.ActiveWindow = windows[0]
    native._is_excel = lambda h:WindowKey(h,100)
    native._window_metadata = lambda w,k:owned[WindowKey(w.Hwnd,k.pid)]
    native._review_pairs = {copy.key:(original.workbook_hash,copy)}
    base = (0,3,(-1,-1),(-1,-1),(0,0,800,600))
    native._review_placements = {(original.key,copy.key):base}
    native.describe = owned.get
    native.com = NS(CoInitialize=Mock(),CoUninitialize=Mock())
    native._suspend_application = lambda *_:app
    native.con = NS(SW_MINIMIZE=6,SW_SHOWMINNOACTIVE=7)
    minimized = set()
    native.gui = NS(IsIconic=lambda h:h in minimized, ShowWindow=Mock(side_effect=lambda h,_:minimized.add(h)),
                    GetForegroundWindow=lambda:app.ActiveWindow.Hwnd,
                    GetWindowPlacement=Mock(return_value=base), SetWindowPlacement=Mock())
    return native, original, copy, app, activated


@pytest.mark.parametrize('count,linked,breaks', [(2,True,1),(4,False,0)])
def test_retry_after_partial_placement_parks_only_retained_windows(count,linked,breaks):
    native, original, copy, app, activated = fixture(count,linked)
    native.gui.SetWindowPlacement.side_effect = [OSError('busy'),None]
    with pytest.raises(OSError):
        native._suspend_pair_physical(original,copy)
    assert native.gui.IsIconic(copy.key.hwnd)
    native._suspend_pair_physical(original,copy)
    assert app.Windows.BreakSideBySide.call_count == breaks
    assert set(activated) == {10,11}
    assert app.ActiveWindow.Hwnd == 10
    native.gui.ShowWindow.assert_called_once_with(11,6)
    assert all(c.args[0] == 10 for c in native.gui.SetWindowPlacement.call_args_list)


def test_receipt_survives_adapter_restart_and_never_overwrites_the_first_placement():
    native, original, copy, app, _ = fixture(4, False)
    fields = {}
    def store(hwnd, key, value):
        fields[hwnd, key] = value
        return True
    native._window_props = NS(get=lambda h,k: fields.get((h,k)), set=store, lock=lambda _:nullcontext())
    first = (0, 1, (-1,-1), (-1,-1), (-1080,30,-200,810))
    receipt = ReviewPlacement(native._window_props, original, copy)
    assert receipt.capture(first) == first
    assert receipt.capture((0,1,(0,0),(0,0),(10,20,500,700))) == first
    native._review_placements.clear()
    assert native.restore_arranged_owner(original, copy)
    assert native._review_placements[(original.key, copy.key)] == first
    del fields[copy.key.hwnd, receipt.name]
    with pytest.raises(PlacementUnavailable):
        receipt.read()
    with pytest.raises(WindowLayoutError):
        native.restore_arranged_owner(original,copy)


@pytest.mark.parametrize('active, iconic, linked, allowed', [
    (0,True,False,True),(0,False,False,False),(2,True,False,False),(0,True,True,False)])
def test_limited_return_requires_parked_copy_unlinked_active_source(active, iconic, linked, allowed):
    native, original, copy, app, activated = fixture(4, linked)
    native.gui.IsIconic = lambda h: iconic and h == copy.key.hwnd
    app.ActiveWindow = app.Windows.Item(active+1)
    assert native.verify_manually_parked(original,copy) == allowed
    assert not activated
    native.gui.ShowWindow.assert_not_called()
    native.gui.SetWindowPlacement.assert_not_called()
    app.Windows.BreakSideBySide.assert_not_called()


@pytest.mark.parametrize('active,linked,allowed', [(0,False,True),(1,False,True),
                                                  (2,False,False),(0,True,False)])
def test_visible_legacy_copy_parks_only_if_both_owned_windows_are_free(active,linked,allowed):
    native, source, copy, app, activated = fixture(4,linked)
    native._review_pairs.clear()
    native._review_placements.clear()
    app.ActiveWindow = app.Windows.Item(active+1)
    if allowed:
        native.park_unlinked_copy(source,copy)
        native.gui.ShowWindow.assert_called_once_with(copy.key.hwnd,7)
        assert app.ActiveWindow.Hwnd == source.key.hwnd
    else:
        with pytest.raises(WindowLayoutError):
            native.park_unlinked_copy(source,copy)
        native.gui.ShowWindow.assert_not_called()
    assert set(activated) <= {source.key.hwnd,copy.key.hwnd}
    native.gui.SetWindowPlacement.assert_not_called()
    app.Windows.BreakSideBySide.assert_not_called()


@pytest.mark.parametrize('mismatch', ['other-link','replaced','unbound','other-active'])
def test_four_window_exit_rejects_unverified_ownership_or_link(mismatch):
    native, original, copy, app, activated = fixture(4,mismatch == 'other-link')
    if mismatch == 'replaced':
        native._review_pairs[copy.key] = (original.workbook_hash,WindowInfo(copy.key,'','sheet','Ledger',True,'other'))
    if mismatch == 'unbound':
        native._review_placements.clear()
    if mismatch == 'other-active':
        app.ActiveWindow = app.Windows.Item(3)
    with pytest.raises(WindowLayoutError):
        native._suspend_pair_physical(original,copy)
    assert set(activated) <= {10,11}
    app.Windows.BreakSideBySide.assert_not_called()
    native.gui.ShowWindow.assert_not_called()
    native.gui.SetWindowPlacement.assert_not_called()


def test_suspend_can_bind_through_the_owned_copy_when_original_nativeom_is_unavailable():
    native, original, copy, app, _ = fixture(4,False)
    del native._suspend_application  # Exercise the actual NativeOM binding path.
    native.gui = NS(EnumChildWindows=lambda hwnd,visit,_:visit(hwnd+100,None),
                    GetClassName=lambda _:'EXCEL7')
    def bind(child, visit):
        if child == original.key.hwnd + 100:
            raise OSError('NativeOM unavailable')
        copy_window = app.Windows.Item(2)
        copy_window.Application = app
        return visit(copy_window)
    native._layout_document_window = bind
    assert native._suspend_application(original,copy) is app
    app.Windows.BreakSideBySide.assert_not_called()
