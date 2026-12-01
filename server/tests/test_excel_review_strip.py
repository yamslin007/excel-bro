from dataclasses import replace
from types import SimpleNamespace

import pytest

from server.app import excel_review_strip as strip_module
from server.app.excel_review_strip import ExcelReviewStrip
from server.app.excel_window_layout import (ExcelWindowLayout, WindowInfo, WindowKey, WindowLayoutError,
                                           WindowsExcelWindows, same_window_owner, window_facts)
from server.app.models import (ExcelReviewLayoutPrepareRequest, NativeReviewStripCommand,
                               NativeReviewStripOpen)

ORIGIN = 'https://localhost:3000'
ORIGINAL, COPY = WindowKey(10, 50), WindowKey(20, 50)
REQUEST = ExcelReviewLayoutPrepareRequest(workbookPathHash='a' * 64, worksheetNameHash='b' * 64,
                                         copySheetName='EB_' + 'c' * 20, copyIdentityVersion=2)


@pytest.fixture(autouse=True)
def _no_real_registry(monkeypatch):
    """`open()` 会先补登记：测试里一律替掉，绝不读真实注册表、不起 PowerShell。"""
    monkeypatch.setattr(strip_module, 'ensure_native_review_strip_registration',
                        lambda: {'state': 'complete'})


class Native:
    def __init__(self):
        self.windows = {
            ORIGINAL: WindowInfo(ORIGINAL, REQUEST.workbookPathHash, REQUEST.worksheetNameHash, 'Target', False),
            COPY: WindowInfo(COPY, 'd' * 64, REQUEST.worksheetNameHash, 'Target', True, REQUEST.copySheetName)}
        self.calls = []
        self.payloads = []
        self.state = 'ready'

    def keys(self):
        return list(self.windows)

    def describe(self, key):
        return self.windows.get(key)

    def review_strip(self, action, original, copy, session, payload=None):
        self.calls.append((action, original.key, copy.key, session))
        if payload is not None:
            self.payloads.append((action, payload))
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


def test_open_repairs_registration_before_mounting(monkeypatch):
    """登记不全时宿主会静默少一项：open() 必须先补登记，再进布局与挂载。"""
    order = []
    native, manager = setup()
    monkeypatch.setattr(strip_module, 'ensure_native_review_strip_registration',
                        lambda: order.append('repair') or {'state': 'repaired'})
    original_strip = native.review_strip

    def strip(action, original, copy, session):
        order.append(action)
        return original_strip(action, original, copy, session)

    monkeypatch.setattr(native, 'review_strip', strip)
    manager.open(REQUEST, ORIGIN)
    assert order == ['repair', 'open']


def test_failed_registration_repair_still_reports_the_real_reason(monkeypatch):
    """补不动登记时不许改变结论：仍按原生条自己的错误路径报。"""
    native, manager = setup()
    monkeypatch.setattr(strip_module, 'ensure_native_review_strip_registration',
                        lambda: {'state': 'failed'})
    native.state = 'ready'
    assert manager.open(REQUEST, ORIGIN)['state'] == 'ready'
    native.windows.pop(COPY)
    with pytest.raises(WindowLayoutError):
        manager.open(REQUEST, ORIGIN)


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


def windows_fixture(monkeypatch, *, present=False, rediscovered=True, rebound=True, refresh_error=None,
                    object_reads_before_ready=0):
    fake = Native()
    bridge = WindowsExcelWindows.__new__(WindowsExcelWindows)
    other = SimpleNamespace(ProgId='Other.Component', Connect=False)
    calls = []
    component = SimpleNamespace(ProtocolVersion=1, FactoryReady=True,
                                OpenComparison=lambda *args: calls.append(('open', *args[:2])) or 'ready',
                                ReadState=lambda _: 'ready')

    class Target:
        """`Connect = True` 是异步的：`Object` 要过几次读才可用（冷连接的真实形状）。"""

        ProgId = 'ExcelBro.ReviewStrip.Connect'
        Connect = False

        def __init__(self, ready_component):
            self.reads = 0
            self.component = ready_component

        @property
        def Object(self):
            self.reads += 1
            return None if self.reads <= object_reads_before_ready else self.component

    target = Target(component)

    class Addins:
        def __init__(self, *addins):
            self.addins = addins
            self.Count = len(addins)

        def Item(self, index):
            return self.addins[index - 1]

        def Update(self):
            calls.append(('update',))
            if not rebound:
                fake.windows.pop(COPY)
            if refresh_error is not None:
                raise refresh_error

    initial = Addins(other, target) if present else Addins(other)
    after = Addins(target, other) if rediscovered else Addins(other)
    windows = {
        key: SimpleNamespace(identity=info, Application=SimpleNamespace(COMAddIns=initial))
        for key, info in fake.windows.items()
    }

    def visit(hwnd, callback):
        key = next(key for key in windows if key.hwnd == hwnd)
        current = windows[key]
        if key == ORIGINAL and ('update',) in calls:
            current = SimpleNamespace(identity=current.identity, Application=SimpleNamespace(COMAddIns=after))
        return callback(current)

    monkeypatch.setattr(bridge, 'com', SimpleNamespace(CoInitialize=lambda: None, CoUninitialize=lambda: None), raising=False)
    monkeypatch.setattr(bridge, 'gui', SimpleNamespace(EnumChildWindows=lambda hwnd, cb, ctx: cb(hwnd, ctx),
                                                       GetClassName=lambda _: 'EXCEL7'), raising=False)
    monkeypatch.setattr(bridge, '_layout_document_window', visit)
    monkeypatch.setattr(bridge, '_window_metadata', lambda window, _: window.identity)
    monkeypatch.setattr(bridge, '_is_excel', lambda hwnd: next((key for key in fake.windows if key.hwnd == hwnd), None))
    monkeypatch.setattr(bridge, 'describe', fake.describe)
    return bridge, windows, calls, target, other


@pytest.mark.parametrize('proxy_disconnected', [False, True])
def test_missing_addin_refresh_rebinds_same_pair_before_connecting(monkeypatch, proxy_disconnected):
    error = RuntimeError('COM proxy invalidated') if proxy_disconnected else None
    if error:
        error.hresult = -2147220995
    bridge, windows, calls, target, other = windows_fixture(monkeypatch, refresh_error=error)
    original, copy = windows[ORIGINAL], windows[COPY]
    assert bridge.review_strip('open', original.identity, copy.identity, 'session') == 'ready'
    assert [call[0] for call in calls] == ['update', 'open']
    assert calls[-1][1] is copy and calls[-1][2] is not original
    assert calls[-1][2].identity == original.identity
    assert target.Connect and not other.Connect


@pytest.mark.parametrize(('action', 'kwargs', 'code', 'updated'), [
    ('open', {'rediscovered': False}, 'STRIP_ADDIN_NOT_DISCOVERED', True),
    ('open', {'rebound': False}, 'STRIP_OWNER_CHANGED', True),
    ('open', {'refresh_error': RuntimeError()}, 'STRIP_DISCOVERY_REFRESH_FAILED', True),
    ('state', {}, 'STRIP_ADDIN_NOT_DISCOVERED', False),
    ('close', {}, 'STRIP_ADDIN_NOT_DISCOVERED', False),
])
def test_missing_addin_without_proven_recovery_stays_unconnected(monkeypatch, action, kwargs, code, updated):
    bridge, windows, calls, target, other = windows_fixture(monkeypatch, **kwargs)
    with pytest.raises(WindowLayoutError) as error:
        bridge.review_strip(action, windows[ORIGINAL].identity, windows[COPY].identity, 'session')
    assert error.value.code == code
    assert calls == ([('update',)] if updated else [])
    assert not target.Connect and not other.Connect


def test_discovered_addin_never_touches_the_registry(monkeypatch):
    bridge, windows, calls, target, other = windows_fixture(monkeypatch, present=True)
    original, copy = windows[ORIGINAL], windows[COPY]
    assert bridge.review_strip('open', original.identity, copy.identity, 'session') == 'ready'
    assert [call[0] for call in calls] == ['open']


def test_configure_on_a_component_without_the_member_says_upgrade(monkeypatch):
    """旧组件（1.0.0.4 之前）没有 `ConfigureSheets`：属性访问本身就会抛。

    这条走的是真路径（发现加载项 → 取 `Object` → 取成员），不是替身直接抛 ——
    只有这样才能证明「缺成员」被翻成 `STRIP_COMPONENT_OUTDATED` 而不是
    HTTP 500「无法与本机对比栏服务完成通信」。旧组件能挂条（open/state 早就有），
    只有当用户点条上另一张表时才暴露 —— 正是线上那次的形状。
    """
    bridge, windows, calls, target, other = windows_fixture(monkeypatch, present=True)
    original, copy = windows[ORIGINAL].identity, windows[COPY].identity
    target.component = SimpleNamespace(ProtocolVersion=1, FactoryReady=True,
                                       OpenComparison=lambda *args: 'ready',
                                       ReadState=lambda _: 'ready')
    assert bridge.review_strip('open', original, copy, 'session') == 'ready'
    with pytest.raises(WindowLayoutError) as error:
        bridge.review_strip('configure', original, copy, 'session', ('3:汇总表3:会员表', 1))
    assert error.value.code == 'STRIP_COMPONENT_OUTDATED'
    # 报错要能说出「升到哪一版」，否则用户只能去翻文档。
    assert error.value.detail == {'stage': 'member', 'member': 'ConfigureSheets', 'required': '1.0.0.4'}


def test_configure_receipt_reaches_a_current_component_intact(monkeypatch):
    """正向锚点：同一个调用点，成员在的时候回执必须原样交给组件。"""
    bridge, windows, calls, target, other = windows_fixture(monkeypatch, present=True)
    original, copy = windows[ORIGINAL].identity, windows[COPY].identity
    seen = []
    target.component = SimpleNamespace(
        ProtocolVersion=1, FactoryReady=True,
        OpenComparison=lambda *args: 'ready', ReadState=lambda _: 'ready',
        ConfigureSheets=lambda *args: seen.append(args) or 'ready')
    assert bridge.review_strip('open', original, copy, 'session') == 'ready'
    assert bridge.review_strip('configure', original, copy, 'session', ('3:汇总表3:会员表', 1)) == 'ready'
    assert seen == [('session', '3:汇总表3:会员表', 1)]


class ComponentFailure(Exception):
    """站 pywintypes.com_error 的形状：原因在 args[2] 的 excepinfo 里。"""

    def __init__(self, message):
        super().__init__(-2147352567, '发生意外。', (0, None, message, None, 0, -2146827284), None)


@pytest.mark.parametrize(('message', 'expected'), [
    ('STRIP_BUSY', 'STRIP_BUSY'),
    ('STRIP_FACTORY_UNAVAILABLE', 'STRIP_FACTORY_UNAVAILABLE'),
    # 窗口摆放与身份：说成「组件不可用」会把人引去重装加载项。
    ('STRIP_PAIR_NOT_LEFT_RIGHT', 'STRIP_PAIR_NOT_LEFT_RIGHT'),
    ('STRIP_FRAME_UNAVAILABLE', 'STRIP_FRAME_UNAVAILABLE'),
    ('STRIP_OWNER_CHANGED', 'STRIP_OWNER_CHANGED'),
    ('STRIP_BUTTON_CLIPPED', 'STRIP_BUTTON_CLIPPED'),
    ('STRIP_INVALID_REQUEST', 'STRIP_COMPONENT_UNAVAILABLE'),
    ('dotnet 崩了', 'STRIP_COMPONENT_UNAVAILABLE'),
])
def test_component_reasons_are_not_swallowed_into_one_generic_code(monkeypatch, message, expected):
    """组件自己说的「忙 / 工厂没好」必须原样报出来，否则界面只剩一句「未能载入」。"""
    bridge, windows, calls, target, other = windows_fixture(monkeypatch)

    def fail(*args):
        raise ComponentFailure(message)

    target.component.OpenComparison = fail
    with pytest.raises(WindowLayoutError) as error:
        bridge.review_strip('open', windows[ORIGINAL].identity, windows[COPY].identity, 'session')
    assert error.value.code == expected
    # 折成泛化码时也要能看出「组件到底说了什么」，否则复查只能靠猜。
    assert error.value.detail['stage'] == 'call'
    assert error.value.detail['code'] == (message if message.startswith('STRIP_') else None)


def test_cold_connect_waits_for_the_component_instead_of_calling_it_unavailable(monkeypatch):
    """刚 `Connect = True` 时 `Object` 还没就绪，不能就此判「组件不可用」。"""
    bridge, windows, calls, target, other = windows_fixture(monkeypatch, object_reads_before_ready=3)
    original, copy = windows[ORIGINAL], windows[COPY]
    assert bridge.review_strip('open', original.identity, copy.identity, 'session') == 'ready'
    assert [call[0] for call in calls] == ['update', 'open']
    assert target.reads > 3


def test_component_that_never_becomes_ready_is_still_reported_unavailable(monkeypatch):
    bridge, windows, calls, target, other = windows_fixture(monkeypatch, object_reads_before_ready=10 ** 6)
    monkeypatch.setattr('server.app.excel_window_layout._COMPONENT_OBJECT_SECONDS', 0.05)
    with pytest.raises(WindowLayoutError) as error:
        bridge.review_strip('open', windows[ORIGINAL].identity, windows[COPY].identity, 'session')
    assert error.value.code == 'STRIP_COMPONENT_UNAVAILABLE'
    assert [call[0] for call in calls] == ['update']
    # 泛化码本身不足以复查：必须留下「卡在哪一步、读了几次」。
    assert error.value.detail['stage'] == 'component'
    assert error.value.detail['step'] == 'object'
    assert error.value.detail['reads'] > 1


def test_discovered_addin_uses_existing_collection_without_refresh(monkeypatch):
    bridge, windows, calls, target, other = windows_fixture(monkeypatch, present=True)
    original, copy = windows[ORIGINAL], windows[COPY]
    assert bridge.review_strip('open', original.identity, copy.identity, 'session') == 'ready'
    assert calls == [('open', copy, original)]
    assert target.Connect and not other.Connect


def test_state_compares_workbook_identity_not_the_active_tab(monkeypatch):
    """进对比会激活两侧工作表：轮询不许把「原表换了标签页」判成换主。

    实机 15:52/15:53 的 `state → STRIP_OWNER_CHANGED` 就落在这里：`command()` 的注释
    与组件 `Identity()` 都只认工作簿（`FullName + Name`），只有这条真路径比到了
    `ActiveSheet`，于是条刚挂上、第一次轮询就把整条会话判死，面板被拉回来。
    """
    bridge, windows, calls, target, other = windows_fixture(monkeypatch, present=True)
    target.Connect = True  # 轮询发生在前一次 open 之后，组件早已连接
    original = windows[ORIGINAL].identity
    windows[ORIGINAL] = SimpleNamespace(identity=replace(original, sheet_hash='f' * 64, sheet_name='Other'),
                                        Application=windows[ORIGINAL].Application)
    assert bridge.review_strip('state', original, windows[COPY].identity, 'session') == 'ready'


def test_state_still_refuses_a_different_workbook_and_names_the_field(monkeypatch):
    bridge, windows, calls, target, other = windows_fixture(monkeypatch, present=True)
    target.Connect = True
    original = windows[ORIGINAL].identity
    windows[ORIGINAL] = SimpleNamespace(identity=replace(original, workbook_hash='e' * 64),
                                        Application=windows[ORIGINAL].Application)
    with pytest.raises(WindowLayoutError) as error:
        bridge.review_strip('state', original, windows[COPY].identity, 'session')
    assert error.value.code == 'STRIP_OWNER_CHANGED'
    # 光有码不算留痕：必须说得出是哪一侧、哪个字段变了。
    assert error.value.detail['stage'] == 'strip-owner'
    assert error.value.detail['original']['workbook_changed'] is True
    assert error.value.detail['original']['sheet_changed'] is False


def test_lease_identity_ignores_tabs_but_not_the_workbook():
    """租约判据只比工作簿；标签页、句柄、副本登记号各有自己的结论。"""
    base = WindowInfo(ORIGINAL, 'a' * 64, 'b' * 64, 'Target', False)
    assert same_window_owner(replace(base, sheet_hash='f' * 64, sheet_name='Other'), base)
    assert not same_window_owner(None, base)
    assert not same_window_owner(replace(base, workbook_hash='c' * 64), base)
    assert not same_window_owner(replace(base, key=WindowKey(11, 50)), base)
    assert not same_window_owner(replace(base, unsaved=True), base)
    assert not same_window_owner(replace(base, review_copy_id='EB_' + 'd' * 20), base)


def test_lease_failures_say_which_side_and_how_many_windows():
    native, manager = setup()
    session = manager.open(REQUEST, ORIGIN)['session']
    native.windows[ORIGINAL] = replace(native.windows[ORIGINAL], workbook_hash='e' * 64)
    with pytest.raises(WindowLayoutError) as error:
        manager.command(session, ORIGIN, 'state')
    assert error.value.code == 'STRIP_OWNER_CHANGED'
    assert error.value.detail['stage'] == 'lease-owner'
    assert error.value.detail['original']['workbook_changed'] is True

    native, manager = setup()
    session = manager.open(REQUEST, ORIGIN)['session']
    native.windows[COPY] = replace(native.windows[COPY], review_copy_id='EB_' + 'e' * 20)
    with pytest.raises(WindowLayoutError) as error:
        manager.command(session, ORIGIN, 'state')
    assert error.value.detail['stage'] == 'lease-copy'
    assert error.value.detail['windows'] == 2
    assert error.value.detail['copy_candidates'] == 0


SHEETS = ['汇总表', '会员表', '订单表']
MULTI = ExcelReviewLayoutPrepareRequest(workbookPathHash='a' * 64, worksheetNameHash='b' * 64,
                                        copySheetName='EB_' + 'c' * 20, copyIdentityVersion=2)


def multi_request(selected='会员表'):
    return NativeReviewStripOpen(**MULTI.model_dump(), sheets=list(SHEETS), selected=selected)


def test_sheets_packet_matches_the_component_wire_format():
    """`"<len>:<name>"` 连写：两端各一份实现，字符串必须逐字相同。"""
    assert strip_module.sheets_packet(SHEETS) == '3:汇总表3:会员表3:订单表'
    assert strip_module.sheets_packet(['结果1']) == '3:结果1'


def test_multi_sheet_open_puts_the_list_on_the_strip_before_returning():
    native, manager = setup()
    result = manager.open(multi_request(), ORIGIN)
    assert [call[0] for call in native.calls] == ['open', 'configure']
    assert native.payloads == [('configure', ('3:汇总表3:会员表3:订单表', 1))]
    assert result['comparisonSheet'] == '会员表'


def test_single_sheet_open_never_configures_navigation():
    native, manager = setup()
    assert manager.open(REQUEST, ORIGIN)['comparisonSheet'] is None
    assert [call[0] for call in native.calls] == ['open']
    assert native.payloads == []


def test_failed_navigation_configuration_closes_the_just_mounted_strip():
    """条显示一张、实际对比另一张，比没有条更难查 —— 配不上就整体关掉。"""
    native, manager = setup()
    original_review = native.review_strip

    def review_strip(action, original, copy, session, payload=None):
        if action == 'configure':
            raise WindowLayoutError('STRIP_BUTTON_CLIPPED')
        return original_review(action, original, copy, session, payload)

    native.review_strip = review_strip
    with pytest.raises(WindowLayoutError) as error:
        manager.open(multi_request(), ORIGIN)
    assert error.value.code == 'STRIP_BUTTON_CLIPPED'
    assert [call[0] for call in native.calls] == ['open', 'close']
    assert not manager.leases


def test_state_reports_the_clicked_sheet_without_switching_anything():
    """条只报告「点了第几张」；切两侧要重算视口，归仍持有已核实视图的前端。"""
    native, manager = setup()
    session = manager.open(multi_request(), ORIGIN)['session']
    native.state = 'navigate:2'
    result = manager.command(session, ORIGIN, 'state')
    assert result['state'] == 'ready'
    assert result['requestedSheet'] == '订单表'
    assert [call[0] for call in native.calls] == ['open', 'configure', 'state']
    assert manager.leases[session].selected == '会员表'


def test_state_rejects_a_navigate_index_outside_the_lease_list():
    native, manager = setup()
    session = manager.open(REQUEST, ORIGIN)['session']   # 单表任务没有清单
    native.state = 'navigate:1'
    with pytest.raises(WindowLayoutError) as error:
        manager.command(session, ORIGIN, 'state')
    assert error.value.code == 'STRIP_SHEET_SCOPE_CHANGED'
    assert error.value.detail['lease_sheets'] == 0


def test_configure_accepts_only_the_same_list_and_a_member_selection():
    native, manager = setup()
    session = manager.open(multi_request(), ORIGIN)['session']
    assert manager.configure(session, ORIGIN, SHEETS, '订单表')['comparisonSheet'] == '订单表'
    assert native.payloads[-1] == ('configure', ('3:汇总表3:会员表3:订单表', 2))
    assert manager.leases[session].selected == '订单表'
    with pytest.raises(WindowLayoutError) as error:
        manager.configure(session, ORIGIN, ['汇总表', '会员表'], '汇总表')
    assert error.value.code == 'STRIP_SHEET_SCOPE_CHANGED'
    assert error.value.detail['stage'] == 'configure'


@pytest.mark.parametrize('payload', [
    {'sheets': [], 'selected': '汇总表'},
    {'sheets': SHEETS, 'selected': '不存在的表'},
    {'sheets': ['a', 'a'], 'selected': 'a'},
    {'sheets': ['x' * 32], 'selected': 'x' * 32},
    {'sheets': ['a%d' % i for i in range(9)], 'selected': 'a0'},
])
def test_open_model_rejects_a_list_the_strip_cannot_show(payload):
    with pytest.raises(ValueError):
        NativeReviewStripOpen(**MULTI.model_dump(), **payload)
