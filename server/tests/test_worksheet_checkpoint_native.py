"""Exercise native attachment, not the service-level workbook replacement."""
from types import SimpleNamespace
from unittest.mock import Mock, PropertyMock
import sys
import pytest
from server.app.worksheet_checkpoint import NativeWorksheetCheckpoint
from server.app.excel_window_layout import WindowKey, path_hash

PATH = r"C:\work\example.xlsx"

@pytest.fixture
def native(monkeypatch):
    monkeypatch.setattr("server.app.worksheet_checkpoint.time.sleep", lambda _: None)
    com = SimpleNamespace(CoInitialize=Mock(), CoUninitialize=Mock())
    monkeypatch.setitem(sys.modules, "pythoncom", com)
    client = SimpleNamespace(GetActiveObject=Mock(side_effect=AssertionError("no active workbook fallback")))
    monkeypatch.setitem(sys.modules, "win32com", SimpleNamespace(client=client))
    monkeypatch.setitem(sys.modules, "win32com.client", client)
    key = WindowKey(10, 20)
    gui = SimpleNamespace(EnumChildWindows=lambda hwnd, callback, arg: callback(11, arg), GetClassName=lambda hwnd: "EXCEL7", IsWindowVisible=lambda hwnd: True)
    adapter = SimpleNamespace(keys=lambda: [key], describe=lambda k: SimpleNamespace(unsaved=False, workbook_hash=path_hash(PATH)),
                             gui=gui, _is_excel=Mock(return_value=key), read=Mock())
    adapter._document_window = lambda child, visit: visit(SimpleNamespace(ActiveSheet=SimpleNamespace(Parent=book))) if (book := adapter.read()) is not None else None
    monkeypatch.setattr("server.app.excel_window_layout.WindowsExcelWindows", lambda: adapter)
    book = SimpleNamespace(FullName=PATH, Path=r"C:\work")
    return adapter, book, com

def attach():
    return NativeWorksheetCheckpoint().workbook(SimpleNamespace(host="excel", workbookPath=PATH))

def test_transient_native_object_failure_retries_read_and_yields_retained_book(native):
    adapter, book, com = native
    adapter.read.side_effect = [None, book]
    with attach() as actual:
        assert actual is book
    assert adapter.read.call_count == 2
    com.CoUninitialize.assert_called_once()

def test_persistent_native_object_failure_is_unavailable_not_identity_change(native):
    adapter, _, com = native
    adapter.read.return_value = None
    with pytest.raises(ValueError, match="对象暂不可读取"):
        with attach():
            pytest.fail("must not execute without a workbook object")
    assert adapter.read.call_count == 3
    com.CoUninitialize.assert_called_once()

def test_actual_identity_mismatch_is_not_retried(native):
    adapter, book, _ = native
    changing = type("ChangingBook", (), {"Path": r"C:\work", "FullName": PropertyMock(side_effect=[PATH, r"C:\other.xlsx"])})()
    adapter.read.side_effect = [changing, book]
    with pytest.raises(ValueError, match="身份发生变化"):
        with attach():
            pytest.fail("wrong workbook was accepted")
    assert adapter.read.call_count == 1

def test_reused_window_between_read_attempts_cannot_be_adopted(native):
    adapter, book, _ = native
    adapter._is_excel.side_effect = [WindowKey(10, 20), WindowKey(10, 99)]
    adapter.read.side_effect = [None, book]
    with pytest.raises(ValueError, match="窗口身份发生变化"):
        with attach():
            pytest.fail("reused window was accepted")
    assert adapter.read.call_count == 1

def test_failure_after_yield_does_not_replay_operation(native):
    adapter, book, _ = native
    adapter.read.return_value = book
    calls = []
    with pytest.raises(RuntimeError, match="operation failed"):
        with attach():
            calls.append("write")
            raise RuntimeError("operation failed")
    assert calls == ["write"]
    assert adapter.read.call_count == 1

def test_identity_metadata_and_execution_use_one_native_object(native):
    adapter, book, _ = native
    adapter.describe = Mock(side_effect=AssertionError("must not reacquire after describe"))
    adapter.read.side_effect = [book, None]
    with attach() as actual:
        assert actual is book
    adapter.describe.assert_not_called()
    assert adapter.read.call_count == 1

def test_duplicate_matching_windows_remain_ambiguous(native):
    adapter, book, _ = native
    adapter.keys = lambda: [WindowKey(10, 20), WindowKey(12, 20)]
    adapter._is_excel.side_effect = lambda hwnd: WindowKey(hwnd, 20)
    adapter.read.return_value = book
    with pytest.raises(ValueError, match="无法唯一定位"):
        with attach():
            pytest.fail("ambiguous workbook accepted")

def test_retry_budget_covers_two_transient_failures_without_replaying_writes(native):
    adapter, book, _ = native
    adapter.read.side_effect = [None, None, book]
    with attach() as actual:
        assert actual is book
    assert adapter.read.call_count == 3


def _wps_app(hwnd, books):
    class GuardedApp:
        Hwnd = hwnd
        Workbooks = books

        @property
        def ActiveWorkbook(self):
            raise AssertionError("must never trust ActiveWorkbook as default target")

    return GuardedApp()


@pytest.fixture
def wps_native(monkeypatch):
    monkeypatch.setattr("server.app.worksheet_checkpoint.time.sleep", lambda _: None)
    com = SimpleNamespace(CoInitialize=Mock(), CoUninitialize=Mock(), IID_IUnknown="iid-iunknown")
    monkeypatch.setitem(sys.modules, "pythoncom", com)
    rot = SimpleNamespace(app=None)

    def get_active(_prog_id):
        if rot.app is None:
            raise OSError("ROT unavailable")
        return rot.app

    client = SimpleNamespace(GetActiveObject=Mock(side_effect=get_active))
    monkeypatch.setitem(sys.modules, "win32com", SimpleNamespace(client=client))
    monkeypatch.setitem(sys.modules, "win32com.client", client)

    state = SimpleNamespace(roots=[100], children={100: [101]}, owners={101: WindowKey(101, 2020)}, windows={})
    gui = SimpleNamespace(
        EnumWindows=lambda cb, arg: [cb(root, arg) for root in state.roots],
        EnumChildWindows=lambda root, cb, arg: [cb(child, arg) for child in state.children.get(root, [])],
        GetClassName=lambda hwnd: "EXCEL7" if hwnd in state.owners else "KPromeMainWindow",
        IsWindowVisible=lambda hwnd: True,
        IsWindow=lambda hwnd: hwnd in state.owners or hwnd in state.roots,
    )
    adapter = SimpleNamespace(
        gui=gui,
        _is_wps=lambda child: state.owners.get(child),
        _document_window=lambda child, visit: (
            None if state.windows.get(child) is None else visit(state.windows[child])
        ),
    )
    monkeypatch.setattr("server.app.excel_window_layout.WindowsExcelWindows", lambda: adapter)
    return state, rot, client, com


def test_wps_initial_delete_workbook_still_enforces_host_window_id(wps_native):
    _state, rot, _client, _com = wps_native
    book = SimpleNamespace(FullName=PATH, Path=r"C:\work")
    rot.app = _wps_app(999, [book])

    with pytest.raises(ValueError, match="无法确认当前 WPS 实例"):
        with NativeWorksheetCheckpoint().workbook(
            SimpleNamespace(host="wps-et", hostWindowId=111, workbookPath=PATH)
        ):
            pytest.fail("initial delete must reject mismatched hostWindowId")


def test_wps_restore_workbook_locates_reopened_original_in_new_process_without_active_workbook(wps_native):
    state, rot, _client, com = wps_native
    other_tab = SimpleNamespace(FullName=r"C:\work\notes.xlsx", Path=r"C:\work")
    reopened_book = SimpleNamespace(FullName=PATH, Path=r"C:\work")
    new_app = _wps_app(888, [other_tab, reopened_book])
    reopened_book.Application = new_app
    other_tab.Application = new_app
    # Even when another tab's EXCEL7 pane is visible and old hostWindowId was 111,
    # restore_workbook inspects explicit window + Workbooks objects and never touches ActiveWorkbook.
    state.windows[101] = SimpleNamespace(ActiveSheet=SimpleNamespace(Parent=other_tab), Application=new_app)
    rot.app = _wps_app(777, [])

    with NativeWorksheetCheckpoint().restore_workbook(
        SimpleNamespace(host="wps-et", hostWindowId=111, workbookPath=PATH)
    ) as actual:
        assert actual is reopened_book
    com.CoUninitialize.assert_called_once()


def test_wps_restore_workbook_rejects_same_filename_at_different_path(wps_native):
    state, _rot, _client, _com = wps_native
    same_name_other_dir = SimpleNamespace(FullName=r"D:\other\example.xlsx", Path=r"D:\other")
    app = _wps_app(888, [same_name_other_dir])
    same_name_other_dir.Application = app
    state.windows[101] = SimpleNamespace(ActiveSheet=SimpleNamespace(Parent=same_name_other_dir), Application=app)

    with pytest.raises(ValueError, match="未找到已打开的原工作簿"):
        with NativeWorksheetCheckpoint().restore_workbook(
            SimpleNamespace(host="wps-et", hostWindowId=111, workbookPath=PATH)
        ):
            pytest.fail("same-name workbook at another path must not be accepted")


def test_wps_restore_workbook_stops_before_write_on_ambiguous_instances(wps_native):
    state, _rot, _client, _com = wps_native
    book_a = SimpleNamespace(FullName=PATH, Path=r"C:\work")
    book_b = SimpleNamespace(FullName=PATH, Path=r"C:\work")
    app_a = _wps_app(888, [book_a])
    app_b = _wps_app(999, [book_b])
    book_a.Application = app_a
    book_b.Application = app_b
    state.roots = [100, 200]
    state.children = {100: [101], 200: [201]}
    state.owners = {101: WindowKey(101, 2020), 201: WindowKey(201, 3030)}
    state.windows = {
        101: SimpleNamespace(ActiveSheet=SimpleNamespace(Parent=book_a), Application=app_a),
        201: SimpleNamespace(ActiveSheet=SimpleNamespace(Parent=book_b), Application=app_b),
    }

    with pytest.raises(ValueError, match="无法唯一定位"):
        with NativeWorksheetCheckpoint().restore_workbook(
            SimpleNamespace(host="wps-et", hostWindowId=111, workbookPath=PATH)
        ):
            pytest.fail("ambiguous WPS instances must stop before write")


def test_wps_restore_workbook_stops_when_rot_holds_distinct_background_instance(wps_native):
    state, rot, _client, _com = wps_native
    visible_book = SimpleNamespace(FullName=PATH, Path=r"C:\work")
    hidden_book = SimpleNamespace(FullName=PATH, Path=r"C:\work")
    visible_app = _wps_app(888, [visible_book])
    hidden_app = _wps_app(999, [hidden_book])
    visible_book.Application = visible_app
    hidden_book.Application = hidden_app
    state.windows[101] = SimpleNamespace(ActiveSheet=SimpleNamespace(Parent=visible_book), Application=visible_app)
    rot.app = hidden_app

    with pytest.raises(ValueError, match="无法唯一定位"):
        with NativeWorksheetCheckpoint().restore_workbook(
            SimpleNamespace(host="wps-et", hostWindowId=111, workbookPath=PATH)
        ):
            pytest.fail("background ROT duplicate must stop before write")


def test_wps_restore_workbook_stops_when_another_visible_wps_window_is_unreadable(wps_native):
    state, _rot, _client, _com = wps_native
    book_a = SimpleNamespace(FullName=PATH, Path=r"C:\work")
    app_a = _wps_app(888, [book_a])
    book_a.Application = app_a
    state.roots = [100, 200]
    state.children = {100: [101], 200: [201]}
    state.owners = {101: WindowKey(101, 2020), 201: WindowKey(201, 3030)}
    state.windows = {
        101: SimpleNamespace(ActiveSheet=SimpleNamespace(Parent=book_a), Application=app_a),
        201: None,
    }

    with pytest.raises(ValueError, match="暂不可读取"):
        with NativeWorksheetCheckpoint().restore_workbook(
            SimpleNamespace(host="wps-et", hostWindowId=111, workbookPath=PATH)
        ):
            pytest.fail("unreadable sibling WPS window must block restore")

