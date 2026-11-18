"""An unrelated template is not permission to change application-wide comparison."""
from types import SimpleNamespace
import pytest
from server.app.excel_window_layout import WindowsExcelWindows, WindowInfo, WindowKey, WindowLayoutError
from server.app.models import ExcelReviewViewport


def fixture(extra=False, sync=False, visible_columns=None):
    actions = []
    class Window:
        def __init__(self, hwnd, row, column):
            self.Hwnd = hwnd
            self.ScrollRow, self.ScrollColumn = row, column
            self.Zoom, self.SplitRow, self.SplitColumn = 100, 0, 0
            self.selection = (row, column)
            self.ActiveSheet = SimpleNamespace(Cells=SimpleNamespace(Item=self.cell))
        def cell(self, row, column):
            def select():
                actions.append(('select', self.Hwnd))
                self.selection = (row, column)
                self.ScrollRow, self.ScrollColumn = row, column
            return SimpleNamespace(Select=select)
        def Activate(self):
            actions.append(('activate', self.Hwnd))
        @property
        def VisibleRange(self):
            return SimpleNamespace(Row=self.ScrollRow, Column=self.ScrollColumn,
                Rows=SimpleNamespace(Count=20),
                Columns=SimpleNamespace(Count=visible_columns(self) if visible_columns else 8))
    original, copy, template = Window(10, 8, 5), Window(20, 37, 11), Window(30, 12, 3)
    template.selection = (15, 7)
    class Collection:
        def __init__(self):
            self.windows = [original, copy] + ([template] if extra else [])
            self.sync = sync
            self.sync_writes = []
        @property
        def Count(self): return len(self.windows)
        def Item(self, i): return self.windows[i-1]
        @property
        def SyncScrollingSideBySide(self):
            if self.sync == 'unknown': raise RuntimeError('unavailable')
            return self.sync
        @SyncScrollingSideBySide.setter
        def SyncScrollingSideBySide(self, value):
            self.sync_writes.append(value)
            self.sync = value
    collection = Collection()
    original.Application = copy.Application = SimpleNamespace(Windows=collection)
    source = WindowInfo(WindowKey(10,1), 'book', 'sheet', '上下文', False)
    before = WindowInfo(WindowKey(20,1), '', 'sheet', '上下文', True, 'EB_'+'a'*20)
    backend = WindowsExcelWindows.__new__(WindowsExcelWindows)
    backend._is_excel = lambda hwnd: {10:source.key,20:before.key}.get(hwnd)
    backend._window_metadata = lambda window,key: {10:source,20:before}.get(window.Hwnd)
    view = ExcelReviewViewport(focusRow=40,focusColumn=13,topRow=37,leftColumn=11)
    return backend, original, copy, template, source, before, collection, view, actions


@pytest.mark.parametrize("narrow_hwnd,widths,grid_width,expected_left", [
    (10, {11: 23, 12: 12, 13: 12}, 38, 12),
    (20, {11: 23, 12: 12, 13: 12}, 38, 12),
    (10, {11: 4, 12: 14, 13: 17}, 27, 13),
    (10, {11: 4, 12: 14, 13: 40}, 27, None),
])
def test_common_origin_fits_the_narrower_grid(narrow_hwnd, widths, grid_width, expected_left):
    def visible_columns(window):
        remaining = grid_width if window.Hwnd == narrow_hwnd else 100
        column = window.ScrollColumn
        while remaining > 0:
            remaining -= widths.get(column, 12)
            column += 1
        return column - window.ScrollColumn

    backend, original, copy, template, source, before, windows, view, actions = fixture(
        extra=True, visible_columns=visible_columns)
    if expected_left is None:
        with pytest.raises(WindowLayoutError) as failure:
            backend._align_verified_viewports(original, copy, source, before, view)
        assert failure.value.code == 'LAYOUT_VIEWPORT_UNVERIFIED'
        assert failure.value.layout_stage == 'viewport-readback'
    else:
        receipt = backend._align_verified_viewports(original, copy, source, before, view)
        for bounds in receipt.values():
            assert (bounds['topRow'], bounds['leftColumn']) == (37, expected_left)
            assert bounds['bottomRow'] > 40 and bounds['rightColumn'] > 13
    assert actions == [('activate', 20), ('select', 20), ('activate', 10), ('select', 10)]
    assert windows.sync_writes == []
    assert (template.selection, template.ScrollRow, template.ScrollColumn, template.Zoom) == ((15, 7), 12, 3, 100)


def test_topology_change_at_clipped_readback_stops_before_adjusting_origin():
    def visible_columns(window):
        if window is original:
            windows.windows.append(template)
        return 3

    backend, original, copy, template, source, before, windows, view, _ = fixture(
        visible_columns=visible_columns)
    with pytest.raises(WindowLayoutError) as failure:
        backend._align_verified_viewports(original, copy, source, before, view)
    assert failure.value.code == 'LAYOUT_VIEWPORT_TOPOLOGY_CHANGED'
    assert original.ScrollColumn == copy.ScrollColumn == 11
    assert windows.sync_writes == []


@pytest.mark.parametrize('clipped_after_restore', [False, True])
def test_narrow_grid_is_verified_after_restoring_sync(clipped_after_restore):
    def visible_columns(window):
        if window is original:
            if clipped_after_restore and windows.sync:
                return 1
            return 3
        return 8

    backend, original, copy, _, source, before, windows, view, _ = fixture(
        sync=True, visible_columns=visible_columns)
    if clipped_after_restore:
        with pytest.raises(WindowLayoutError) as failure:
            backend._align_verified_viewports(original, copy, source, before, view)
        assert failure.value.code == 'LAYOUT_VIEWPORT_UNVERIFIED'
        assert failure.value.layout_stage == 'viewport-readback'
    else:
        receipt = backend._align_verified_viewports(original, copy, source, before, view)
        assert receipt['original']['leftColumn'] == receipt['copy']['leftColumn'] == 12
    assert windows.sync_writes == [False, True]


@pytest.mark.parametrize('extra,sync', [(False,False),(False,True),(True,False)])
def test_verified_pair_local_alignment_preserves_template(extra, sync):
    b,o,c,t,s,p,windows,v,actions = fixture(extra, sync)
    untouched = (t.selection,t.ScrollRow,t.ScrollColumn,t.Zoom)
    receipt = b._align_verified_viewports(o,c,s,p,v)
    assert receipt['original'] == receipt['copy'] == dict(topRow=37,leftColumn=11,bottomRow=56,rightColumn=18)
    assert all(r['topRow'] <= 40 < r['bottomRow'] and r['leftColumn'] <= 13 < r['rightColumn'] for r in receipt.values())
    assert o.selection == c.selection == (40,13)
    assert (t.selection,t.ScrollRow,t.ScrollColumn,t.Zoom) == untouched
    assert windows.sync is sync
    assert windows.sync_writes == ([False,True] if sync else [])
    assert all(a[1] != 30 for a in actions)


@pytest.mark.parametrize('case,code', [
    ('missing','LAYOUT_VIEWPORT_TARGET_MISSING'),
    ('duplicate','LAYOUT_VIEWPORT_TARGET_DUPLICATE'),
    ('replaced','LAYOUT_WINDOW_CHANGED'),
    ('sync','LAYOUT_VIEWPORT_SYNC_UNVERIFIED'),
    ('unknown','LAYOUT_VIEWPORT_SYNC_UNVERIFIED'),
])
def test_rejected_topology_has_distinct_reason_and_zero_view_mutations(case,code):
    b,o,c,t,s,p,windows,v,actions = fixture(True)
    if case == 'missing': windows.windows.remove(c)
    if case == 'duplicate': windows.windows.append(c)
    if case == 'replaced': b._window_metadata = lambda *_: None
    if case == 'sync': windows.sync = True
    if case == 'unknown': windows.sync = 'unknown'
    with pytest.raises(WindowLayoutError) as error:
        b._align_verified_viewports(o,c,s,p,v)
    assert error.value.code == code
    assert actions == []
    assert windows.sync_writes == []
    assert (o.ScrollRow,o.ScrollColumn,c.ScrollRow,c.ScrollColumn) == (8,5,37,11)
    assert (t.selection,t.ScrollRow,t.ScrollColumn) == ((15,7),12,3)


def test_third_sync_change_during_activation_stops_before_selecting():
    b,o,c,t,s,p,windows,v,actions = fixture(True)
    c.Activate = lambda: setattr(windows,'sync',True)
    with pytest.raises(WindowLayoutError) as error:
        b._align_verified_viewports(o,c,s,p,v)
    assert error.value.code == 'LAYOUT_VIEWPORT_SYNC_UNVERIFIED'
    assert actions == []
    assert windows.sync_writes == []


def test_membership_replacement_cannot_reuse_retained_wrapper():
    b,o,c,t,s,p,windows,v,actions = fixture(True)
    replacement = SimpleNamespace(Hwnd=c.Hwnd)
    windows.windows[1] = replacement
    read = b._window_metadata
    b._window_metadata = lambda window,key: None if window is replacement else read(window,key)
    with pytest.raises(WindowLayoutError) as error:
        b._align_verified_viewports(o,c,s,p,v)
    assert error.value.code == 'LAYOUT_WINDOW_CHANGED'
    assert actions == [] and windows.sync_writes == []


def test_window_joining_during_activation_is_not_global_permission():
    b,o,c,t,s,p,windows,v,actions = fixture(False)
    c.Activate = lambda: windows.windows.append(t)
    with pytest.raises(WindowLayoutError) as error:
        b._align_verified_viewports(o,c,s,p,v)
    assert error.value.code == 'LAYOUT_VIEWPORT_TOPOLOGY_CHANGED'
    assert actions == [] and windows.sync_writes == []


def test_global_compare_still_refuses_even_an_owned_third_copy():
    b,o,c,t,s,p,windows,v,actions = fixture(True)
    b._review_pairs = {WindowKey(30,1): (s.workbook_hash, t)}
    with pytest.raises(WindowLayoutError) as error:
        b._compare_verified_windows(o,c,s,p)
    assert error.value.code == 'LAYOUT_COMPARISON_AMBIGUOUS'
    assert actions == [] and windows.sync_writes == []
    assert (c.ScrollRow,c.ScrollColumn) == (37,11)


@pytest.mark.parametrize('other_pair', [False, True])
def test_one_template_syncs_only_the_verified_original_and_copy(other_pair):
    backend, original, copy, template, source, before, windows, view, actions = fixture(True)
    app = original.Application
    app.ActiveWindow = original
    copy.Caption = 'before.xlsx'
    partners = {original.Hwnd, template.Hwnd} if other_pair else set()
    app.CommandBars = SimpleNamespace(GetPressedMso=lambda control: app.ActiveWindow.Hwnd in partners)
    for target in (original, copy):
        target.Activate = lambda w=target: setattr(app, 'ActiveWindow', w)
    item = windows.Item
    windows.Item = lambda index: copy if index == copy.Caption else item(index)
    def link(caption):
        assert caption == copy.Caption and app.ActiveWindow is original and not partners
        partners.update((original.Hwnd, copy.Hwnd))
        return True
    windows.CompareSideBySideWith = link
    backend._linked_pairs = {}
    if other_pair:
        with pytest.raises(WindowLayoutError, match='排列'):
            backend._compare_verified_windows(original, copy, source, before)
        assert not windows.sync_writes and not backend._linked_pairs
    else:
        assert backend._compare_verified_windows(original, copy, source, before) == 'enabled'
        viewport = backend._align_verified_viewports(original, copy, source, before, view)
        assert viewport['original'] == viewport['copy']
        assert windows.sync_writes == [True, False, True]
    assert (template.selection,template.ScrollRow,template.ScrollColumn) == ((15,7),12,3)


def test_final_readback_does_not_claim_success_after_topology_changed():
    b,o,c,t,s,p,windows,v,actions = fixture(False)
    observe = type(o).VisibleRange.fget
    class ChangedWindow(type(o)):
        @property
        def VisibleRange(self):
            windows.windows.append(t)
            return observe(self)
    o.__class__ = ChangedWindow
    with pytest.raises(WindowLayoutError) as error:
        b._align_verified_viewports(o,c,s,p,v)
    assert error.value.code == 'LAYOUT_VIEWPORT_TOPOLOGY_CHANGED'
    assert (t.selection,t.ScrollRow,t.ScrollColumn,t.Zoom) == ((15,7),12,3,100)
    assert windows.sync_writes == []
