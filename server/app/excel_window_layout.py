"""Local Excel review layout and workbook-scoped cleanup.

The compatibility copy is archived locally before closing the same verified COM
workbook. No window close messages, application creation or arbitrary execution.
"""
from __future__ import annotations

import hashlib
import logging
import ntpath
import re
import zipfile
import secrets
import sys
import threading
import time
from dataclasses import dataclass

from .app_data import application_data_root
from .capabilities import capability_float, capability_int
from .excel_review_format_diagnostic import format_stage
from .excel_review_layout_diagnostic import layout_stage
from .excel_review_placement import ReviewPlacement, WindowProperties, PlacementUnavailable
from .models import (
    ExcelSavedReviewFormatRequest,
    ExcelReviewCopyCloseRequest,
    ExcelReviewCopyCloseResult,
    ExcelReviewLayoutPrepareRequest,
    ExcelReviewLayoutResult,
    ExcelReviewPaneMeasurement,
)

logger = logging.getLogger('uvicorn.error.excel_review_strip')


class WindowLayoutError(Exception):
    def __init__(self, code: str, detail: dict | None = None):
        self.code = code
        # 本地留痕用的结构化细节（阶段、错误类型、HRESULT、窗口矩形）。
        # 只落本机日志，绝不进 HTTP 响应或界面文案：里面可以有句柄与坐标。
        self.detail = dict(detail or {})
        # Never expose COM exceptions, titles or full paths.
        super().__init__("无法安全完成本次窗口排列；原表未因此写入，请手动并排查看。")


# 组件（ExcelBro.ReviewStrip）自己会抛这几个原因，且前端 `safeStripCodes` 已认识；
# 其余码一律折成 STRIP_COMPONENT_UNAVAILABLE，不让未知码冒充已知结论。
# `STRIP_PAIR_NOT_LEFT_RIGHT` / `STRIP_FRAME_UNAVAILABLE` 来自 `ReviewStrip.cs` 的
# `VerifyPair`：前者是两窗（DWM 物理可见边缘）没有真正左右并排，后者是读不到可见边框。
# `STRIP_OWNER_CHANGED` 同族：两个窗口不是同一进程/同一对簿、或根本不是两个窗口。
# 这些都是「窗口摆放与身份」的结论，不是「组件没装好」，折成 COMPONENT_UNAVAILABLE
# 会把人引到重装加载项上去 —— 2026-11-25 实机失败就是这么被藏住的。
# `STRIP_INVALID_REQUEST` 仍折：前端没有它的文案，出现了就是请求构造本身要改。
# `STRIP_BUTTON_CLIPPED` 要透出来：原因是「原表窗口里停靠着聊天窗格，条放不下退出
# 按钮」，前端据此先收起窗格再挂一次（见 `compactReviewPane.ts`）——折了就没法做这个
# 恢复。
_COMPONENT_CODES = frozenset({
    'STRIP_BUSY', 'STRIP_SESSION_MISMATCH', 'STRIP_FACTORY_UNAVAILABLE',
    'STRIP_PAIR_NOT_LEFT_RIGHT', 'STRIP_FRAME_UNAVAILABLE', 'STRIP_OWNER_CHANGED',
    'STRIP_BUTTON_CLIPPED',
})
# 旧组件缺少成员时的 COM 码：属性访问本身就会抛，且抛在 `_call_component` 之外。
_UNKNOWN_MEMBER_HRESULTS = frozenset({-2147352570, -2147352573})  # DISP_E_UNKNOWNNAME / MEMBERNOTFOUND
# 每个成员是从哪个组件版本开始有的 —— 报错里要能说出「升到哪一版」。
_COMPONENT_MEMBER_VERSION = {'ConfigureSheets': '1.0.0.4'}


def _review_strip_member(component, name: str):
    """取组件成员；旧组件没有这个成员时给一句能照做的报错。

    不拦这一步，缺成员会以 AttributeError/COM 错误冒到 API 层变成 HTTP 500，
    面板上只会写「无法与本机对比栏服务完成通信」，与真因（组件版本旧）无关。
    """
    outdated = WindowLayoutError('STRIP_COMPONENT_OUTDATED', {
        'stage': 'member', 'member': name,
        'required': _COMPONENT_MEMBER_VERSION.get(name, 'unknown')})
    try:
        member = getattr(component, name)
    except Exception as exc:
        if isinstance(exc, AttributeError) or getattr(exc, 'hresult', None) in _UNKNOWN_MEMBER_HRESULTS:
            raise outdated from exc
        raise
    if not callable(member):
        raise outdated
    return member

# 冷连接时 OnConnection 与工厂初始化都在宿主 UI 线程上跑，置 Connect=True 会先返回。
# 这两段是「等它跑完」的上界，超时仍按原判据报错，不当成成功。
_COMPONENT_OBJECT_SECONDS = 1.5
_COMPONENT_FACTORY_SECONDS = 1.0


def path_hash(path: str) -> str:
    canonical = ntpath.normpath(path).replace("\\", "/").lower()
    return hashlib.sha256(canonical.encode("utf-8")).hexdigest()


@dataclass(frozen=True)
class WindowKey:
    hwnd: int
    pid: int


@dataclass(frozen=True)
class WindowInfo:
    key: WindowKey
    workbook_hash: str
    sheet_hash: str
    sheet_name: str
    unsaved: bool
    review_copy_id: str = ""


@dataclass(frozen=True)
class CopyCloseReceipt:
    accepted: bool
    recovery_path: str | None = None


def same_window_owner(info: "WindowInfo | None", expected: "WindowInfo | None") -> bool:
    """租约身份 = **工作簿**，不是当前标签页。

    `ExcelReviewStrip.command` 早就写明「Tabs may differ after entering comparison.
    Window ownership does not.」，组件自己的 `VerifyPair. Identity()` 也只取
    `FullName + Name`。所以进入对比之后原表的活动标签页变了**不算换主** ——
    只有窗口句柄、工作簿身份、路径有无、副本登记号变了才算。

    进入对比（`select_copy_sheet`）本身会激活两侧的工作表，判据若比到标签页，
    第一次状态轮询就会把整条会话判死：实机表现是「条刚挂上就断，面板被拉回来」。
    """
    return bool(info and expected and info.key == expected.key
                and info.workbook_hash == expected.workbook_hash
                and info.unsaved == expected.unsaved
                and info.review_copy_id == expected.review_copy_id)


def window_facts(info: "WindowInfo | None", expected: "WindowInfo | None" = None) -> dict:
    """本地留痕用：只说「哪个字段对不上」，不写标题、不写完整路径。"""
    if info is None:
        return {"described": False}
    facts = {"described": True, "hwnd": info.key.hwnd, "pid": info.key.pid, "unsaved": info.unsaved}
    if expected is not None:
        facts["hwnd_changed"] = info.key != expected.key
        facts["workbook_changed"] = info.workbook_hash != expected.workbook_hash
        facts["sheet_changed"] = info.sheet_hash != expected.sheet_hash
        facts["review_copy_changed"] = info.review_copy_id != expected.review_copy_id
    return facts


@dataclass
class _Ticket:
    origin: str
    expires: float
    request: ExcelReviewLayoutPrepareRequest
    original: WindowKey
    baseline: frozenset[WindowKey]


class ExcelWindowLayout:
    def __init__(self, backend=None, clock=time.monotonic, sleep=time.sleep):
        self.backend = backend  # Injected fake in tests; native created lazily.
        self.clock, self.sleep = clock, sleep
        self._tickets: dict[str, _Ticket] = {}
        self._lock = threading.Lock()

    def _native(self):
        if self.backend is None:
            self.backend = WindowsExcelWindows()
        return self.backend

    def prepare(self, request: ExcelReviewLayoutPrepareRequest, origin: str) -> str:
        with self._lock:
            self._tickets = {k: v for k, v in self._tickets.items() if v.expires > self.clock()}
            if len(self._tickets) >= capability_int("excelWindowLayout", "maxTickets"):
                raise WindowLayoutError("LAYOUT_BUSY")
            native = self._native()
            baseline = frozenset(native.keys())
            matches = [key for key in baseline if self._original(native.describe(key), request)]
            if len(matches) != 1:
                raise WindowLayoutError("LAYOUT_ORIGINAL_AMBIGUOUS")
            token = secrets.token_urlsafe(32)
            self._tickets[token] = _Ticket(origin, self.clock() + capability_int("excelWindowLayout", "ticketTtlSeconds"),
                                           request.model_copy(deep=True), matches[0], baseline)
            return token

    @staticmethod
    def _original_workbook(info: WindowInfo | None, request: ExcelReviewLayoutPrepareRequest) -> bool:
        return bool(info and not info.unsaved and info.workbook_hash == request.workbookPathHash)

    @staticmethod
    def _original(info: WindowInfo | None, request: ExcelReviewLayoutPrepareRequest) -> bool:
        return bool(ExcelWindowLayout._original_workbook(info, request)
                    and info.sheet_hash == request.worksheetNameHash)

    @staticmethod
    def _copy(info: WindowInfo | None, request) -> bool:
        if not info:
            return False
        if info.review_copy_id:
            return (request.copyIdentityVersion == 2 and info.review_copy_id == request.copySheetName
                    and (info.sheet_hash == request.worksheetNameHash or info.sheet_name == request.copySheetName))
        # Existing pending reviews remain addressable with their old visible nonce.
        return info.sheet_name == request.copySheetName

    def saved_review_format(self, request: ExcelSavedReviewFormatRequest, *, live=False):
        with self._lock:
            with format_stage('native-initialize'):
                native = self._native()
            with format_stage('owner-selection'):
                originals = [info for key in native.keys() if (info := native.describe(key))
                             and self._original_workbook(info, request)]
                if len(originals) != 1:
                    raise WindowLayoutError('FORMAT_WORKBOOK_AMBIGUOUS')
            result = (native.saved_review_format(originals[0], request, live=True) if live
                      else native.saved_review_format(originals[0], request))
            with format_stage('owner-recheck'):
                if native.describe(originals[0].key) != originals[0]:
                    raise WindowLayoutError('FORMAT_WORKBOOK_CHANGED')
            return result

    def measure(self, request: ExcelReviewLayoutPrepareRequest) -> ExcelReviewPaneMeasurement:
        # Read-only, no ticket creation/consumption, window mutation or persistence.
        # A unique saved original AND this unsaved nonce copy must still exist.
        with self._lock:
            native = self._native()
            observations = [native.describe(key) for key in native.keys()]
            originals = [info for info in observations if self._original(info, request)]
            copies = [info for info in observations if info and info.unsaved and self._copy(info, request)]
            if len(originals) != 1 or len(copies) != 1:
                raise WindowLayoutError("LAYOUT_MEASUREMENT_AMBIGUOUS")
            original, copy = originals[0], copies[0]
            width = native.client_width_css_px(original.key)
            work_area = native.work_area_width_css_px(original.key)
            if native.describe(original.key) != original or native.describe(copy.key) != copy:
                raise WindowLayoutError("LAYOUT_WINDOW_CHANGED")
            return ExcelReviewPaneMeasurement(clientWidthCssPx=width, workAreaWidthCssPx=work_area)

    def view_copy(self, request: ExcelReviewLayoutPrepareRequest, action: str):
        """Reuse or park an existing nonce copy. Never close, save or write cells."""
        with self._lock:
            native = self._native()
            observations = [native.describe(key) for key in native.keys()]
            # Parking a v2-owned workbook is a window operation, not selecting a
            # snapshot tab. Either side may have navigated since opening review.
            # Require the unique saved original and unique hidden nonce copy;
            # legacy copies and resume retain their existing tab-level checks.
            workbook_scoped = action == "suspend" and request.copyIdentityVersion == 2
            originals = [info for info in observations if
                         (self._original_workbook(info, request) if workbook_scoped else self._original(info, request))]
            copies = [info for info in observations if
                      (self._copy_for_close(info, request) if workbook_scoped else self._copy(info, request))]
            if len(originals) != 1 or len(copies) != 1 or not copies[0].unsaved:
                with layout_stage('owner-selection'):
                    raise WindowLayoutError("LAYOUT_COPY_AMBIGUOUS")
            original, copy = originals[0], copies[0]
            with layout_stage('owner-recheck'):
                if native.describe(original.key) != original or native.describe(copy.key) != copy:
                    raise WindowLayoutError("LAYOUT_WINDOW_CHANGED")
                if workbook_scoped and isinstance(native, WindowsExcelWindows):
                    if not native.restore_arranged_owner(original, copy):
                        if native.verify_manually_parked(original, copy):
                            return {"status": "suspended", "copyRetained": True, "restoration": "already_parked"}
                        with layout_stage('suspend-window-restore'):
                            native.park_unlinked_copy(original, copy)
                        return {"status": "suspended", "copyRetained": True, "restoration": "kept_current_placement"}
            if action == "resume":
                if request.copyIdentityVersion == 2 and copy.sheet_name == request.copySheetName:
                    if not hasattr(native, 'promote_copy_label'):
                        raise WindowLayoutError("LAYOUT_UNAVAILABLE")
                    native.promote_copy_label(original, copy, request.copySheetName)
                    copy = native.describe(copy.key)
                    if not self._copy(copy, request) or copy.sheet_hash != original.sheet_hash:
                        raise WindowLayoutError("LAYOUT_COPY_CHANGED")
                return native.position_pair(original.key, copy.key, original, copy)
            if action != "suspend" or not hasattr(native, "suspend_pair"):
                raise WindowLayoutError("LAYOUT_UNAVAILABLE")
            with layout_stage('suspend-window-restore'):
                native.suspend_pair(original, copy)
            return {"status": "suspended", "copyRetained": True}

    def select_copy_sheet(self, request: ExcelReviewLayoutPrepareRequest):
        """Align an owned comparison pair. A visible fallback pane may use one bounded reflow."""
        with self._lock:
            with layout_stage('native-initialize'):
                native = self._native()
            with layout_stage('owner-selection'):
                if request.copyIdentityVersion != 2:
                    raise WindowLayoutError("LAYOUT_COPY_CHANGED")
                observations = [native.describe(key) for key in native.keys()]
                originals = [info for info in observations if self._original(info, request)]
                copies = [info for info in observations if info and info.review_copy_id == request.copySheetName]
                if len(originals) != 1 or len(copies) != 1 or not copies[0].unsaved:
                    raise WindowLayoutError("LAYOUT_COPY_AMBIGUOUS")
            original, copy = originals[0], copies[0]
            with layout_stage('owner-recheck'):
                if native.describe(original.key) != original or native.describe(copy.key) != copy:
                    raise WindowLayoutError("LAYOUT_WINDOW_CHANGED")
            with layout_stage('sheet-selection'):
                native.select_pair_sheet(original, copy)
            with layout_stage('selected-sheet-recheck'):
                selected = native.describe(copy.key)
                if native.describe(original.key) != original or not selected or not selected.unsaved or not self._copy(selected, request):
                    raise WindowLayoutError("LAYOUT_COPY_CHANGED")
            if request.viewport is not None:
                with layout_stage('viewport-binding'):
                    if not hasattr(native, 'align_pair_viewport'):
                        raise WindowLayoutError("LAYOUT_VIEWPORT_UNAVAILABLE")
                    try:
                        receipt = native.align_pair_viewport(original, selected, request.viewport)
                    except WindowLayoutError as refusal:
                        width = request.viewport.occupiedPaneWidthCssPx
                        if (width is None or refusal.code != 'LAYOUT_VIEWPORT_UNVERIFIED'
                                or getattr(refusal, 'layout_stage', None) != 'viewport-readback'
                                or not isinstance(native, WindowsExcelWindows)):
                            raise
                        with layout_stage('viewport-rebalance'):
                            native.position_pair(original.key, selected.key, original, selected, occupied_pane_width=width)
                        receipt = native.align_pair_viewport(original, selected, request.viewport)
                with layout_stage('viewport-final-recheck'):
                    if native.describe(original.key) != original or native.describe(copy.key) != selected:
                        raise WindowLayoutError("LAYOUT_WINDOW_CHANGED")
                return {"status": "selected", "viewport": receipt}
            return {"status": "selected"}

    @staticmethod
    def _copy_for_close(info: WindowInfo | None, request) -> bool:
        if not info:
            return False
        if request.copyIdentityVersion == 2:
            return info.review_copy_id == request.copySheetName
        return not info.review_copy_id and info.sheet_name == request.copySheetName

    def close_copy(self, request: ExcelReviewLayoutPrepareRequest | ExcelReviewCopyCloseRequest) -> ExcelReviewCopyCloseResult:
        """Close only the identified copy; retain a recovery file before discarding it.

        Protocol v4 is required at the HTTP boundary so a new pane cannot invoke
        an older bridge with unsafe window-level or unarchived close behavior.
        """
        native = self._native()
        if not hasattr(native, "close_workbook"):
            # The platform/host offers no verified workbook-close primitive. Degrade to
            # manual close rather than guessing (no TerminateProcess, no scripts, and
            # deliberately **no** WM_CLOSE fallback — that message targets a window,
            # not a workbook, and once aimed wrong it prompts to save the user's
            # original workbook).
            return ExcelReviewCopyCloseResult(status="unsupported", layoutVersion=4, copyClosed=False)
        observations = [native.describe(key) for key in native.keys()]
        # A saved workbook whose active sheet carries this review's nonce is the user's
        # own "save as"/replace of the copy. That file is theirs: never auto-discard it.
        if any(info and not info.unsaved and self._copy_for_close(info, request) for info in observations):
            return ExcelReviewCopyCloseResult(status="user_saved", layoutVersion=4, copyClosed=False)
        copies = [info for info in observations if info and info.unsaved and self._copy_for_close(info, request)]
        if len(copies) > 1:
            # Two distinct windows claim this session's nonce: refusing is the only safe
            # answer (guessing which is ours could close an unrelated workbook).
            return ExcelReviewCopyCloseResult(status="ambiguous", layoutVersion=4, copyClosed=False)
        if not copies:
            if request.copyIdentityVersion == 2 and any(info and info.unsaved and
                    (info.review_copy_id == request.copySheetName or info.sheet_hash == request.worksheetNameHash)
                    for info in observations):
                return ExcelReviewCopyCloseResult(status="identity_lost", layoutVersion=4, copyClosed=False)
            # Idempotent: repeat cleanup, or the user already closed the copy themselves.
            return ExcelReviewCopyCloseResult(status="already_closed", layoutVersion=4, copyClosed=True)
        originals = [info for info in observations if bool(info and not info.unsaved and info.workbook_hash == request.workbookPathHash)]
        if len(originals) != 1:
            return ExcelReviewCopyCloseResult(status="identity_lost", layoutVersion=4, copyClosed=False)
        copy, original = copies[0], originals[0]
        # Re-verify both identities before handing the copy to the workbook adapter.
        if native.describe(copy.key) != copy or native.describe(original.key) != original:
            return ExcelReviewCopyCloseResult(status="identity_lost", layoutVersion=4, copyClosed=False)
        if hasattr(native, "prepare_close_pair"):
            # Restore the verified original window before the owned copy disappears.
            # This activates the window, never changes either active worksheet.
            native.prepare_close_pair(original, copy)
            if native.describe(copy.key) != copy or native.describe(original.key) != original:
                return ExcelReviewCopyCloseResult(status="identity_lost", layoutVersion=4, copyClosed=False)
        receipt = native.close_workbook(copy.key, copy)
        if not receipt.accepted:
            return ExcelReviewCopyCloseResult(status="failed", layoutVersion=4, copyClosed=False,
                                             recoveryCopyPath=receipt.recovery_path)
        deadline = self.clock() + capability_float("reviewCopyLifecycle", "closeWaitSeconds")
        interval = capability_int("reviewCopyLifecycle", "closePollIntervalMs") / 1000
        while self.clock() < deadline:
            if native.describe(copy.key) is None:
                return ExcelReviewCopyCloseResult(status="closed", layoutVersion=4, copyClosed=True, recoveryCopyPath=receipt.recovery_path)
            self.sleep(interval)
        # Still on screen after the deadline. We have NO dialog evidence, so we must not
        # infer that the host is asking to save: a slow close or an unrelated modal looks
        # exactly the same from here. Report "close not confirmed" and let the user look.
        return ExcelReviewCopyCloseResult(status="close_unconfirmed", layoutVersion=4, copyClosed=False, recoveryCopyPath=receipt.recovery_path)

    def arrange(self, token: str, origin: str) -> ExcelReviewLayoutResult:
        with self._lock:
            ticket = self._tickets.get(token)
            if not ticket or ticket.origin != origin or ticket.expires <= self.clock():
                raise WindowLayoutError("LAYOUT_TICKET_UNAVAILABLE")
            # One use, even on partial positioning failure. Never replay old HWNDs.
            del self._tickets[token]
            native = self._native()
            deadline = min(ticket.expires, self.clock() + capability_float("excelWindowLayout", "copyWaitSeconds"))
            while True:
                if not self._original(native.describe(ticket.original), ticket.request):
                    raise WindowLayoutError("LAYOUT_ORIGINAL_CHANGED")
                candidates = []
                for key in set(native.keys()) - ticket.baseline:
                    info = native.describe(key)
                    if info and info.unsaved and self._copy(info, ticket.request):
                        candidates.append(key)
                if len(candidates) > 1:
                    raise WindowLayoutError("LAYOUT_COPY_AMBIGUOUS")
                if candidates:
                    copy = candidates[0]
                    # Recheck both identities immediately before any window mutation.
                    original_info = native.describe(ticket.original)
                    if not self._original(original_info, ticket.request):
                        raise WindowLayoutError("LAYOUT_ORIGINAL_CHANGED")
                    info = native.describe(copy)
                    if not info or not info.unsaved or not self._copy(info, ticket.request):
                        raise WindowLayoutError("LAYOUT_COPY_CHANGED")
                    if self.clock() >= deadline:
                        raise WindowLayoutError("LAYOUT_TICKET_UNAVAILABLE")
                    result = native.position_pair(ticket.original, copy, original_info, info,
                                                  lambda: self.clock() < deadline)
                    if not isinstance(result, ExcelReviewLayoutResult):
                        raise WindowLayoutError("LAYOUT_POSITION_UNVERIFIED")
                    return result
                if self.clock() >= deadline:
                    raise WindowLayoutError("LAYOUT_COPY_NOT_FOUND")
                self.sleep(capability_int("excelWindowLayout", "pollIntervalMs") / 1000)


class WindowsExcelWindows:
    def __init__(self):
        if sys.platform != "win32":
            raise WindowLayoutError("LAYOUT_WINDOWS_ONLY")
        try:
            import win32api
            import win32con
            import win32gui
            import win32process
            import pythoncom
            from win32com.client import dynamic
        except ImportError:
            raise WindowLayoutError("LAYOUT_DEPENDENCY_MISSING") from None
        self.api, self.con, self.gui, self.process = win32api, win32con, win32gui, win32process
        self.com, self.dynamic = pythoncom, dynamic
        self._review_placements = {}
        self._review_pairs = {}
        self._linked_pairs = {}
        self._window_props = WindowProperties()

    def _only_review_windows(self, collection, original: WindowInfo, copy: WindowInfo) -> bool:
        # Global Compare/Break/Sync operations require exactly this pair. Another
        # retained review copy is still a third window, not global permission.
        handles = [int(collection.Item(i).Hwnd) for i in range(1, int(collection.Count) + 1)]
        return sorted(handles) == sorted([original.key.hwnd, copy.key.hwnd])

    def _viewport_membership(self, collection, expected):
        """Read handles only for unrelated windows; verify metadata only for targets."""
        windows = [collection.Item(i) for i in range(1, int(collection.Count) + 1)]
        handles = [int(window.Hwnd) for window in windows]
        for target in expected:
            count = handles.count(target.key.hwnd)
            if not count:
                raise WindowLayoutError('LAYOUT_VIEWPORT_TARGET_MISSING')
            if count != 1:
                raise WindowLayoutError('LAYOUT_VIEWPORT_TARGET_DUPLICATE')
            window = windows[handles.index(target.key.hwnd)]
            if (self._is_excel(target.key.hwnd) != target.key
                    or self._window_metadata(window, target.key) != target):
                raise WindowLayoutError('LAYOUT_WINDOW_CHANGED')
        return tuple(sorted(handles))

    def _three_window_pair(self, left, right, source, before, *, linked):
        """With one extra window, both targets must independently report their comparison state.

        A single remaining window cannot form a separate pair. Never activate that window.
        A linked pair must also be the exact one this service established for this copy.
        """
        app = left.Application
        windows = app.Windows
        if windows.Count != 3 or not before.review_copy_id:
            return False
        members = self._viewport_membership(windows, (source, before))
        if len(set(members)) != 3 or any(key.hwnd in members and key not in (source.key, before.key)
                                        for key in getattr(self, '_review_pairs', {})):
            return False
        if linked and getattr(self, '_linked_pairs', {}).get((source.key, before.key)) != (
                source.workbook_hash, before.review_copy_id):
            return False
        try:
            active = int(app.ActiveWindow.Hwnd)
            if active not in (source.key.hwnd, before.key.hwnd):
                return False
            commands = app.CommandBars
            for target in (right, left):
                if self._viewport_membership(windows, (source, before)) != members:
                    return False
                if int(app.ActiveWindow.Hwnd) != int(target.Hwnd):
                    target.Activate()
                if int(app.ActiveWindow.Hwnd) != int(target.Hwnd):
                    return False
                pressed = commands.GetPressedMso('ViewSideBySide')
                if type(pressed) not in (bool, int) or pressed not in (0, 1, -1) or bool(pressed) != linked:
                    return False
            return self._viewport_membership(windows, (source, before)) == members
        except Exception:
            return False

    @staticmethod
    def _viewport_sync_state(collection):
        try:
            state = collection.SyncScrollingSideBySide
        except Exception:
            raise WindowLayoutError('LAYOUT_VIEWPORT_SYNC_UNVERIFIED') from None
        # COM booleans may be VARIANT_BOOL integers. Do not coerce unknown objects.
        if type(state) not in (bool, int) or state not in (False, True, -1):
            raise WindowLayoutError('LAYOUT_VIEWPORT_SYNC_UNVERIFIED')
        return bool(state)

    def suspend_pair(self, original: WindowInfo, copy: WindowInfo):
        import ctypes as ct
        # position_pair captures WINDOWPLACEMENT in PMv2 coordinates. Restoring it
        # from a default-DPI worker virtualizes those same coordinates a second time.
        user = ct.WinDLL("user32", use_last_error=True)
        user.SetThreadDpiAwarenessContext.argtypes = [ct.c_void_p]
        user.SetThreadDpiAwarenessContext.restype = ct.c_void_p
        previous = user.SetThreadDpiAwarenessContext(ct.c_void_p(-4))
        if not previous:
            raise WindowLayoutError("LAYOUT_DPI_UNAVAILABLE")
        try:
            self._suspend_pair_physical(original, copy)
        finally:
            user.SetThreadDpiAwarenessContext(previous)

    def _suspend_pair_physical(self, original: WindowInfo, copy: WindowInfo):
        if self.describe(original.key) != original or self.describe(copy.key) != copy:
            raise WindowLayoutError("LAYOUT_WINDOW_CHANGED")
        placement = getattr(self, '_review_placements', {}).get((original.key, copy.key))
        if placement and self.gui.IsIconic(copy.key.hwnd) and self.verify_manually_parked(original, copy):
            if self._placement_matches(original.key, placement):
                return
        # Bind read-only first. A failed binding must never replay a mutation.
        if original.key.pid == copy.key.pid:
            self.com.CoInitialize()
            try:
                with layout_stage('suspend-document-binding'):
                    app = self._suspend_application(original, copy)
                with layout_stage('suspend-link-check'):
                    self._leave_review_link(app, original, copy)
            finally:
                self.com.CoUninitialize()
        if self.describe(original.key) != original or self.describe(copy.key) != copy:
            raise WindowLayoutError("LAYOUT_WINDOW_CHANGED")
        if not self.gui.IsIconic(copy.key.hwnd):
            self.gui.ShowWindow(copy.key.hwnd, self.con.SW_MINIMIZE)
        if self.describe(original.key) != original or self.describe(copy.key) != copy:
            raise WindowLayoutError("LAYOUT_WINDOW_CHANGED")
        if placement:
            self.gui.SetWindowPlacement(original.key.hwnd, placement)
            # Keep WINDOWPLACEMENT workspace coordinates intact; do not feed them
            # to SetWindowPos (which expects screen coordinates). Verify the saved
            # show state and normal rectangle under the same DPI context as capture.
            if not self._placement_matches(original.key, placement):
                raise WindowLayoutError("LAYOUT_POSITION_UNVERIFIED")
        else:
            self.gui.ShowWindow(original.key.hwnd, self.con.SW_MAXIMIZE)
            if self.gui.GetWindowPlacement(original.key.hwnd)[1] != self.con.SW_MAXIMIZE:
                raise WindowLayoutError("LAYOUT_POSITION_UNVERIFIED")
        if not self.gui.IsIconic(copy.key.hwnd):
            raise WindowLayoutError("LAYOUT_POSITION_UNVERIFIED")
        if self.describe(original.key) != original or self.describe(copy.key) != copy:
            raise WindowLayoutError("LAYOUT_WINDOW_CHANGED")
        getattr(self, '_linked_pairs', {}).pop((original.key, copy.key), None)

    def _placement_matches(self, key, placement):
        actual = self.gui.GetWindowPlacement(key.hwnd)
        tolerance = capability_int("excelWindowLayout", "positionTolerancePixels")
        return actual[1] == placement[1] and all(
            abs(a-b) <= tolerance for a, b in zip(actual[4], placement[4]))

    def _suspend_application(self, original, copy):
        last_error = None
        for owner in (original, copy):
            children = []
            self.gui.EnumChildWindows(owner.key.hwnd, lambda h, _: children.append(h)
                                      if self.gui.GetClassName(h) == 'EXCEL7' else None, None)
            def owned_application(window):
                if int(window.Hwnd) != owner.key.hwnd or self._window_metadata(window, owner.key) != owner:
                    raise WindowLayoutError('LAYOUT_WINDOW_CHANGED')
                return window.Application
            for child in children:
                try:
                    return self._layout_document_window(child, owned_application)
                except WindowLayoutError as exc:
                    if exc.code != 'LAYOUT_DOCUMENT_UNAVAILABLE':
                        raise
                    last_error = exc
                except OSError as exc:
                    last_error = exc
        raise WindowLayoutError('LAYOUT_DOCUMENT_UNAVAILABLE') from last_error

    def verify_arranged_owner(self, original, copy):
        retained = self._review_pairs.get(copy.key)
        if (not copy.review_copy_id or not retained or retained[0] != original.workbook_hash
                or retained[1].review_copy_id != copy.review_copy_id
                or (original.key, copy.key) not in self._review_placements):
            raise WindowLayoutError('LAYOUT_COMPARISON_AMBIGUOUS')

    def restore_arranged_owner(self, original, copy):
        retained = self._review_pairs.get(copy.key)
        if retained and (retained[0] != original.workbook_hash or
                         retained[1].review_copy_id != copy.review_copy_id):
            raise WindowLayoutError('LAYOUT_WINDOW_CHANGED')
        try:
            placement = ReviewPlacement(self._window_props, original, copy).read()
        except PlacementUnavailable as exc:
            raise WindowLayoutError('LAYOUT_WINDOW_CHANGED') from exc
        if placement is None:
            if (original.key, copy.key) in self._review_placements:
                raise WindowLayoutError('LAYOUT_WINDOW_CHANGED')
            return False
        self._review_placements[(original.key, copy.key)] = placement
        self._review_pairs[copy.key] = (original.workbook_hash, copy)
        return True

    def verify_manually_parked(self, original, copy):
        """Legacy receipt: observe only. Never claim the pre-comparison geometry."""
        def parked():
            return (self.describe(original.key) == original and self.describe(copy.key) == copy
                    and self.gui.IsIconic(copy.key.hwnd) and not self.gui.IsIconic(original.key.hwnd)
                    and self.gui.GetForegroundWindow() == original.key.hwnd)
        if original.key.pid != copy.key.pid or not copy.review_copy_id or not parked():
            return False
        self.com.CoInitialize()
        try:
            app = self._suspend_application(original, copy)
            members = self._viewport_membership(app.Windows, (original, copy))
            if int(app.ActiveWindow.Hwnd) != original.key.hwnd:
                return False
            pressed = app.CommandBars.GetPressedMso('ViewSideBySide')
            return (type(pressed) in (bool, int) and pressed == 0 and parked()
                    and int(app.ActiveWindow.Hwnd) == original.key.hwnd
                    and self._viewport_membership(app.Windows, (original, copy)) == members)
        finally:
            self.com.CoUninitialize()

    def park_unlinked_copy(self, original, copy):
        """Nonce-owned legacy pair. Preserve the source's current dimensions."""
        if (original.key.pid != copy.key.pid or original.key == copy.key or original.unsaved
                or not copy.unsaved or not copy.review_copy_id or not original.workbook_hash
                or self.gui.IsIconic(original.key.hwnd) or self.gui.IsIconic(copy.key.hwnd)):
            raise WindowLayoutError('LAYOUT_ORIGINAL_PLACEMENT_MISSING')
        self.com.CoInitialize()
        try:
            app = self._suspend_application(original, copy)
            members = self._viewport_membership(app.Windows, (original, copy))
            placement = self.gui.GetWindowPlacement(original.key.hwnd)
            def check_current():
                now = self.gui.GetWindowPlacement(original.key.hwnd)
                if (now[1] != placement[1] or now[4] != placement[4]
                        or self._viewport_membership(app.Windows, (original, copy)) != members
                        or int(app.ActiveWindow.Hwnd) != original.key.hwnd):
                    raise WindowLayoutError('LAYOUT_WINDOW_CHANGED')
                pressed = app.CommandBars.GetPressedMso('ViewSideBySide')
                if type(pressed) not in (bool, int) or pressed != 0:
                    raise WindowLayoutError('LAYOUT_COMPARISON_AMBIGUOUS')
            with layout_stage('suspend-link-check'):
                self._leave_review_link(app, original, copy, require_unlinked=True)
            check_current()
            self.gui.ShowWindow(copy.key.hwnd, self.con.SW_SHOWMINNOACTIVE)
            check_current()
            if not self.gui.IsIconic(copy.key.hwnd):
                raise WindowLayoutError('LAYOUT_POSITION_UNVERIFIED')
        finally:
            self.com.CoUninitialize()

    def _leave_review_link(self, app, original, copy, *, require_unlinked=False):
        windows = app.Windows
        pair = (original, copy)
        members = self._viewport_membership(windows, pair)
        targets = {}
        for i in range(1, windows.Count + 1):
            window = windows.Item(i)
            handle = int(window.Hwnd)
            if handle in (original.key.hwnd, copy.key.hwnd):
                targets[handle] = window
        if len(targets) != 2:
            raise WindowLayoutError('LAYOUT_WINDOW_CHANGED')
        if len(members) > 2 and not require_unlinked:
            self.verify_arranged_owner(original, copy)

        def verify():
            if (self._viewport_membership(windows, pair) != members or
                    int(app.ActiveWindow.Hwnd) not in (original.key.hwnd, copy.key.hwnd)):
                raise WindowLayoutError('LAYOUT_WINDOW_CHANGED')

        def link_states():
            states = []
            for owner in (copy, original):
                verify()
                window = targets[owner.key.hwnd]
                if self._window_metadata(window, owner.key) != owner:
                    raise WindowLayoutError('LAYOUT_WINDOW_CHANGED')
                if int(app.ActiveWindow.Hwnd) != owner.key.hwnd:
                    window.Activate()
                verify()
                if int(app.ActiveWindow.Hwnd) != owner.key.hwnd:
                    raise WindowLayoutError('LAYOUT_WINDOW_CHANGED')
                pressed = app.CommandBars.GetPressedMso('ViewSideBySide')
                if type(pressed) not in (bool, int) or pressed not in (0, 1, -1):
                    raise WindowLayoutError('LAYOUT_COMPARISON_AMBIGUOUS')
                states.append(bool(pressed))
            verify()
            return states

        states = link_states()
        if not any(states):
            return  # Both retained windows already independent. No global break.
        if require_unlinked or not all(states) or len(members) > 3:
            raise WindowLayoutError('LAYOUT_COMPARISON_AMBIGUOUS')
        if len(members) == 3 and not self._three_window_pair(
                targets[original.key.hwnd], targets[copy.key.hwnd],
                original, copy, linked=True):
            raise WindowLayoutError('LAYOUT_COMPARISON_AMBIGUOUS')
        verify()
        with layout_stage('suspend-break'):
            windows.BreakSideBySide()
            if any(link_states()):
                raise WindowLayoutError('LAYOUT_COMPARISON_AMBIGUOUS')

    def prepare_close_pair(self, original: WindowInfo, copy: WindowInfo):
        # Uses the same identity-checked break/placement restoration as explicit exit.
        if copy.review_copy_id and not self.restore_arranged_owner(original, copy):
            if self.verify_manually_parked(original, copy):
                return
            raise WindowLayoutError('LAYOUT_ORIGINAL_PLACEMENT_MISSING')
        self.suspend_pair(original, copy)

    def _is_excel(self, hwnd: int) -> WindowKey | None:
        import ctypes as ct
        from ctypes import wintypes as wt
        try:
            if not self.gui.IsWindow(hwnd) or self.gui.GetClassName(hwnd) != "XLMAIN":
                return None
            pid = self.process.GetWindowThreadProcessId(hwnd)[1]
            kernel = ct.WinDLL("kernel32", use_last_error=True)
            kernel.OpenProcess.argtypes, kernel.OpenProcess.restype = [wt.DWORD, wt.BOOL, wt.DWORD], wt.HANDLE
            kernel.CloseHandle.argtypes = [wt.HANDLE]
            kernel.QueryFullProcessImageNameW.argtypes = [wt.HANDLE, wt.DWORD, wt.LPWSTR, ct.POINTER(wt.DWORD)]
            handle = kernel.OpenProcess(0x1000, False, pid)
            if not handle:
                return None
            try:
                text, size = ct.create_unicode_buffer(32768), wt.DWORD(32768)
                if not kernel.QueryFullProcessImageNameW(handle, 0, text, ct.byref(size)):
                    return None
                return WindowKey(hwnd, pid) if ntpath.basename(text.value).lower() == "excel.exe" else None
            finally:
                kernel.CloseHandle(handle)
        except Exception:
            return None

    def request_close(self, key: WindowKey) -> bool:
        """**已停用**：面向窗口的 `WM_CLOSE`，不是面向文档的关闭。

        保留仅为让历史测试与文档里的旧结论仍可追溯。**任何调用点都不得使用它** ——
        顶层窗口句柄与副本工作簿在 Excel 真实拓扑下不是 1:1，实机上曾打到**原表**
        的保存提示（见 `docs/REVIEW_COPY_LIFECYCLE_ACCEPTANCE_2026-10-14.md` §11）。
        现行关闭原语是 `close_workbook`。
        """
        raise WindowLayoutError("LAYOUT_WINDOW_CLOSE_PRIMITIVE_DISABLED")

    @staticmethod
    def _book_review_id(book) -> str:
        # A hidden constant string, never evaluated and never a Range/Cells read.
        try:
            marker = book.Names.Item("_EB_ReviewCopyId")
            if bool(marker.Visible):
                return ""
            match = re.fullmatch(r'=\"(EB_[0-9a-f]{20})\"', str(marker.RefersTo))
            return match.group(1) if match else ""
        except Exception:
            return ""

    @staticmethod
    def _copy_book_matches(book, expected: WindowInfo) -> bool:
        # Read the retained Workbook itself, never reacquire ActiveWorkbook/Parent.
        # New copies can contain multiple snapshot sheets; legacy unmarked copies remain single-sheet.
        identity_matches = (WindowsExcelWindows._book_review_id(book) == expected.review_copy_id
                            if expected.review_copy_id else re.fullmatch(r"EB_[0-9a-f]{20}", expected.sheet_name) is not None)
        names = [str(book.Sheets.Item(i).Name) for i in range(1, int(book.Sheets.Count) + 1)]
        return (expected.unsaved and identity_matches
                and str(book.Path) == "" and (bool(expected.review_copy_id) or len(names) == 1)
                and names.count(expected.sheet_name) == 1
                and int(book.FileFormat) == 51)

    def select_pair_sheet(self, original: WindowInfo, copy: WindowInfo):
        if not copy.review_copy_id or self.describe(original.key) != original or self.describe(copy.key) != copy:
            raise WindowLayoutError("LAYOUT_WINDOW_CHANGED")
        def children_of(key):
            children = []
            self.gui.EnumChildWindows(key.hwnd, lambda h, _: children.append(h)
                                      if self.gui.GetClassName(h) == "EXCEL7" else None, None)
            if not children:
                raise WindowLayoutError("LAYOUT_UNAVAILABLE")
            return children
        child, original_child = children_of(copy.key)[0], children_of(original.key)[0]
        self.com.CoInitialize()
        try:
            with layout_stage('copy-document-binding'):
                book = self._layout_document_window(child, lambda window: window.ActiveSheet.Parent)
            if book is None or not self._copy_book_matches(book, copy):
                raise WindowLayoutError("LAYOUT_COPY_CHANGED")
            sheets = [book.Worksheets.Item(i) for i in range(1, int(book.Worksheets.Count) + 1)]
            matches = [sheet for sheet in sheets if hashlib.sha256(str(sheet.Name).encode("utf-8")).hexdigest() == original.sheet_hash]
            if len(matches) != 1 or self.describe(original.key) != original or self.describe(copy.key) != copy:
                raise WindowLayoutError("LAYOUT_COPY_CHANGED")
            with layout_stage('sheet-activation'):
                matches[0].Activate()
            def refocus(window):
                if self._window_metadata(window, original.key) != original:
                    raise WindowLayoutError("LAYOUT_WINDOW_CHANGED")
                with layout_stage('original-activation'):
                    window.Activate()
            with layout_stage('original-document-binding'):
                self._layout_document_window(original_child, refocus)
            selected = self.describe(copy.key)
            if not selected or selected.review_copy_id != copy.review_copy_id or selected.sheet_hash != original.sheet_hash:
                raise WindowLayoutError("LAYOUT_COPY_CHANGED")
            if hasattr(self, '_review_pairs'):
                self._review_pairs[copy.key] = (original.workbook_hash, selected)
        finally:
            self.com.CoUninitialize()

    def align_pair_viewport(self, original: WindowInfo, copy: WindowInfo, viewport):
        """Final view operation after layout/tab activation. Metadata only; no cell data access."""
        if self.describe(original.key) != original or self.describe(copy.key) != copy:
            raise WindowLayoutError("LAYOUT_WINDOW_CHANGED")
        children = {}
        for key in (original.key, copy.key):
            children[key] = []
            self.gui.EnumChildWindows(key.hwnd, lambda h, _, k=key: children[k].append(h)
                if self.gui.GetClassName(h) == "EXCEL7" else None, None)
        if not all(children.values()):
            raise WindowLayoutError("LAYOUT_VIEWPORT_UNAVAILABLE")
        self.com.CoInitialize()
        try:
            with layout_stage('original-document-binding'):
                def align_copy(left):
                    with layout_stage('copy-document-binding'):
                        return self._layout_document_window(children[copy.key][0], lambda right:
                            self._align_verified_viewports(left, right, original, copy, viewport))
                result = self._layout_document_window(children[original.key][0], align_copy)
            if result is None:
                raise WindowLayoutError("LAYOUT_VIEWPORT_UNVERIFIED")
            return result
        finally:
            self.com.CoUninitialize()

    def _layout_document_window(self, child, visit):
        # Other bridge callers retain their compatibility behavior. Here callback
        # failures must escape intact rather than turning into a generic None.
        try:
            return self._document_window(child, visit, raise_errors=True)
        except WindowLayoutError as exc:
            if exc.code == 'FORMAT_DOCUMENT_UNAVAILABLE':
                raise WindowLayoutError('LAYOUT_DOCUMENT_UNAVAILABLE') from exc
            raise

    def review_strip(self, action: str, original: WindowInfo, copy: WindowInfo, session: str, payload=None):
        """Call one fixed UI component, only in this verified Excel process."""
        refresh_requested = object()

        def child_of(key):
            children = []
            self.gui.EnumChildWindows(key.hwnd, lambda h, _: children.append(h)
                                      if self.gui.GetClassName(h) == 'EXCEL7' else None, None)
            if not children:
                raise WindowLayoutError('STRIP_DOCUMENT_UNAVAILABLE')
            return children[0]

        self.com.CoInitialize()
        try:
            def visit(window, *, can_refresh):
                facts = None
                if self._is_excel(original.key.hwnd) == original.key:
                    try:
                        facts = self._window_metadata(window, original.key)
                    except Exception:  # noqa: BLE001 - 读不到就是「没证明」，下面统一报
                        facts = None
                # 挂条那一刻要求严格相等（配对身份正在建立）；之后的 state/close 只认
                # 工作簿身份 —— 进对比时两侧都换过标签页，组件自己也只比工作簿。
                matches = facts == original if action == 'open' else same_window_owner(facts, original)
                if not matches:
                    raise WindowLayoutError('STRIP_OWNER_CHANGED', {
                        'stage': 'strip-owner', 'action': action,
                        'original': window_facts(facts, original)})
                try:
                    addins = window.Application.COMAddIns
                    addin = self._review_strip_addin(addins)
                except Exception as exc:
                    raise WindowLayoutError('STRIP_DISCOVERY_FAILED') from exc
                if addin is None:
                    if not can_refresh:
                        raise WindowLayoutError('STRIP_ADDIN_NOT_DISCOVERED')
                    if self.describe(copy.key) != copy:
                        raise WindowLayoutError('STRIP_OWNER_CHANGED')
                    logger.info('native_review_strip discovery=missing refresh=requested pid=%s', original.key.pid)
                    try:
                        addins.Update()
                    except Exception as exc:
                        # Office can invalidate the current COM proxies during Update.
                        # Rebind the same verified pair below even if this proxy disconnected.
                        if getattr(exc, 'hresult', None) != -2147220995:  # CO_E_OBJNOTCONNECTED
                            raise WindowLayoutError('STRIP_DISCOVERY_REFRESH_FAILED') from exc
                    return refresh_requested
                if action == 'open':
                    logger.info('native_review_strip discovery=present source=%s pid=%s',
                                'initial' if can_refresh else 'refresh', original.key.pid)
                try:
                    if action == 'open' and not addin.Connect:
                        addin.Connect = True
                    if not addin.Connect:
                        raise WindowLayoutError('STRIP_NOT_CONNECTED')
                except WindowLayoutError:
                    raise
                except Exception as exc:
                    raise WindowLayoutError('STRIP_CONNECTION_FAILED') from exc
                try:
                    # Connect 是异步的：置 True 返回时 OnConnection 可能还没跑完，
                    # 紧跟着读 Object / FactoryReady 会读到「还没就绪」，于是把一次
                    # 正常的冷连接误判成组件不可用。这里给两段有界的等待。
                    step = 'object'
                    component, reads = self._await_attribute(addin, 'Object', _COMPONENT_OBJECT_SECONDS)
                    if component is None:
                        raise WindowLayoutError('STRIP_COMPONENT_UNAVAILABLE',
                                                {'stage': 'component', 'step': step, 'reads': reads,
                                                 'pid': original.key.pid})
                    step = 'protocol'
                    if int(component.ProtocolVersion) != 1:
                        raise WindowLayoutError('STRIP_VERSION_MISMATCH')
                    step = 'factory'
                    if action == 'open':
                        factory, reads = self._await_attribute(
                            component, 'FactoryReady', _COMPONENT_FACTORY_SECONDS, truthy=True)
                        if not factory:
                            raise WindowLayoutError('STRIP_FACTORY_UNAVAILABLE', {'reads': reads})
                except WindowLayoutError:
                    raise
                except Exception as exc:
                    logger.warning('native_review_strip component step=%s error=%s hresult=%s',
                                   step, type(exc).__name__, getattr(exc, 'hresult', None))
                    raise WindowLayoutError('STRIP_COMPONENT_UNAVAILABLE', {
                        'stage': 'component', 'step': step, 'error': type(exc).__name__,
                        'hresult': str(getattr(exc, 'hresult', None)), 'pid': original.key.pid}) from exc
                if action == 'open':
                    logger.info('native_review_strip component=ready pid=%s', original.key.pid)
                if action == 'close':
                    self._call_component(component.CloseComparison, session)
                    return 'closed'
                if action == 'state':
                    return str(self._call_component(component.ReadState, session))
                if action == 'configure':
                    # payload = (表清单包, 选中索引)。清单只在挂条与回执时下发，
                    # 组件自己校验「清单不许换、只接受刚点的那张」。
                    # `ConfigureSheets` 是 1.0.0.4 才有的成员：旧组件上**属性访问本身**
                    # 就抛，而且抛在 `_call_component` 之外 —— 不拦住就会被当成
                    # HTTP 500「无法与本机对比栏服务完成通信」，用户看到的话与真因无关。
                    method = _review_strip_member(component, 'ConfigureSheets')
                    packet, selected = payload
                    return str(self._call_component(method, session, packet, selected))
                if action != 'open' or self.describe(copy.key) != copy:
                    raise WindowLayoutError('STRIP_OWNER_CHANGED')
                def open_pair(before):
                    if (self._is_excel(copy.key.hwnd) != copy.key or self._window_metadata(before, copy.key) != copy
                            or self._is_excel(original.key.hwnd) != original.key
                            or self._window_metadata(window, original.key) != original):
                        raise WindowLayoutError('STRIP_OWNER_CHANGED')
                    # 组件的 VerifyPair 用 DWM 物理可见边缘判左右，服务端这里读同一
                    # 两个矩形：失败时把它落进本地日志，才能区分「真没并排」与
                    # 「并排了但组件认定不成立」。
                    rects = {}
                    for side, key in (('copy', copy.key), ('original', original.key)):
                        try:
                            rects[side] = self._visible_rect(key.hwnd)
                        except Exception:
                            rects[side] = None
                    try:
                        return str(self._call_component(component.OpenComparison, before, window, session,
                            capability_int('nativeReviewStrip', 'heightPoints'), capability_int('nativeReviewStrip', 'leaseSeconds')))
                    except WindowLayoutError as error:
                        error.detail = {**error.detail, 'rects': rects}
                        raise
                return self._layout_document_window(child_of(copy.key), open_pair)
            result = self._layout_document_window(child_of(original.key),
                                                  lambda window: visit(window, can_refresh=action == 'open'))
            if result is not refresh_requested:
                return result
            if self.describe(original.key) != original or self.describe(copy.key) != copy:
                raise WindowLayoutError('STRIP_OWNER_CHANGED')
            return self._layout_document_window(child_of(original.key), lambda window: visit(window, can_refresh=False))
        finally:
            self.com.CoUninitialize()

    @staticmethod
    def _component_code(exc) -> str | None:
        """把组件自己抛的 `STRIP_*` 原因从 COM 异常里取回来。

        COM 异常文本里混着 HRESULT 与描述，组件用 `InvalidOperationException("STRIP_BUSY")`
        这类消息表达「忙 / 会话不符 / 工厂未就绪」。以前整段被折成
        `STRIP_COMPONENT_UNAVAILABLE`，界面上只剩一句「未能载入」，排查时既分不出
        是忙、是版本、还是工厂没就绪。
        """
        parts = []
        args = getattr(exc, 'args', ())
        if len(args) > 2 and isinstance(args[2], tuple):
            parts.extend(str(part) for part in args[2] if part)
        parts.append(str(exc))
        match = re.search(r'STRIP_[A-Z_]+', ' '.join(parts))
        return match.group(0) if match else None

    @staticmethod
    def _await_attribute(target, name: str, timeout: float, *, truthy: bool = False):
        """有界等待某个属性就绪；超时返回当时读到的值与读次数，由调用方按原判据报错。"""
        deadline = time.monotonic() + timeout
        reads = 0
        last_error = None
        while True:
            reads += 1
            try:
                value = getattr(target, name)
            except Exception as exc:
                value, last_error = None, exc
            try:
                ready = bool(value) if truthy else value is not None
            except Exception:
                ready = False
            if ready:
                return value, reads
            if time.monotonic() >= deadline:
                logger.warning('native_review_strip await name=%s reads=%s error=%s value=%r',
                               name, reads,
                               type(last_error).__name__ if last_error is not None else None, value)
                return value, reads
            time.sleep(0.05)

    def _call_component(self, method, *args):
        """组件调用统一出口：只放行前端已认识的码，其余仍算组件不可用。"""
        try:
            return method(*args)
        except Exception as exc:
            code = self._component_code(exc)
            logger.warning('native_review_strip component-call code=%s error=%s hresult=%s',
                           code, type(exc).__name__, getattr(exc, 'hresult', None))
            raise WindowLayoutError(
                code if code in _COMPONENT_CODES else 'STRIP_COMPONENT_UNAVAILABLE',
                {'stage': 'call', 'code': code, 'error': type(exc).__name__,
                 'hresult': str(getattr(exc, 'hresult', None))}) from exc

    @staticmethod
    def _review_strip_addin(addins):
        progid = 'ExcelBro.ReviewStrip.Connect'
        try:
            addin = addins.Item(progid)
            if addin is not None:
                return addin
        except Exception:
            pass
        # A failed named lookup alone does not prove absence. Verify against
        # the host collection before refreshing; never connect another add-in.
        for index in range(1, int(addins.Count) + 1):
            addin = addins.Item(index)
            if str(addin.ProgId).casefold() == progid.casefold():
                return addin
        return None

    def _align_verified_viewports(self, original, copy, expected_original, expected_copy, viewport):
        from .models import ExcelReviewViewportReceipt, ExcelReviewVisibleRange
        def verify():
            if expected_original.unsaved or not expected_copy.unsaved:
                raise WindowLayoutError("LAYOUT_WINDOW_CHANGED")
            for window, expected in ((original, expected_original), (copy, expected_copy)):
                if (self._is_excel(expected.key.hwnd) != expected.key or int(window.Hwnd) != expected.key.hwnd
                        or self._window_metadata(window, expected.key) != expected):
                    raise WindowLayoutError("LAYOUT_WINDOW_CHANGED")
            if expected_original.sheet_hash != expected_copy.sheet_hash:
                raise WindowLayoutError("LAYOUT_COPY_CHANGED")
        with layout_stage('viewport-identity'):
            verify()
        # Frozen/split panes require a multi-pane viewport contract; do not claim
        # a single rectangle is aligned in that unsupported topology.
        with layout_stage('viewport-topology'):
            if any(int(window.SplitRow) or int(window.SplitColumn) for window in (original, copy)):
                raise WindowLayoutError("LAYOUT_VIEWPORT_SPLIT_UNSUPPORTED")
            same_process = expected_original.key.pid == expected_copy.key.pid
            collection = original.Application.Windows
            scopes = [(collection, (expected_original, expected_copy))] if same_process else [
                (collection, (expected_original,)), (copy.Application.Windows, (expected_copy,))]
            memberships = [self._viewport_membership(windows, targets) for windows, targets in scopes]
            states = [self._viewport_sync_state(windows) for windows, _ in scopes]
            # Additional windows need either independent views or fresh proof of
            # the pair we linked. Separate applications never mutate global sync.
            synchronized = same_process and len(memberships[0]) == 2 and states[0]
            linked_with_extra = (same_process and states[0] and len(memberships[0]) == 3 and
                                 self._three_window_pair(original, copy, expected_original, expected_copy, linked=True))
            synchronized = synchronized or linked_with_extra
            if any(states) and not synchronized:
                raise WindowLayoutError('LAYOUT_VIEWPORT_SYNC_UNVERIFIED')
        def verify_local_scope():
            verify()
            for (windows, targets), membership in zip(scopes, memberships):
                if self._viewport_membership(windows, targets) != membership:
                    raise WindowLayoutError('LAYOUT_VIEWPORT_TOPOLOGY_CHANGED')
                if self._viewport_sync_state(windows):
                    raise WindowLayoutError('LAYOUT_VIEWPORT_SYNC_UNVERIFIED')

        def observe(window, left_column):
            visible = window.VisibleRange
            row, column = int(visible.Row), int(visible.Column)
            bottom = row + int(visible.Rows.Count) - 1
            right = column + int(visible.Columns.Count) - 1
            if (row != viewport.topRow or column != left_column or
                    int(window.ScrollRow) != row or int(window.ScrollColumn) != column or
                    not row <= viewport.focusRow < bottom or right < column):
                raise WindowLayoutError("LAYOUT_VIEWPORT_UNVERIFIED")
            return ExcelReviewVisibleRange(topRow=row, leftColumn=column, bottomRow=bottom, rightColumn=right)

        def read_pair(left_column):
            return ExcelReviewViewportReceipt(
                original=observe(original, left_column), copy=observe(copy, left_column))

        left_column = viewport.leftColumn
        try:
            if synchronized:
                with layout_stage('viewport-sync-disable'):
                    collection.SyncScrollingSideBySide = False
            # Select may scroll. Activate each retained window first, select, and
            # only THEN set the contextual origin. Re-focus original BEFORE final
            # scrolling so no subsequent activation can overwrite the viewport.
            for window in (copy, original):
                with layout_stage('viewport-selection'):
                    verify_local_scope()
                    window.Activate()
                    verify_local_scope()
                    window.ActiveSheet.Cells.Item(viewport.focusRow, viewport.focusColumn).Select()
            with layout_stage('viewport-zoom'):
                verify_local_scope()
                copy.Zoom = original.Zoom
            for window in (copy, original):
                with layout_stage('viewport-scroll'):
                    verify_local_scope()
                    window.ScrollRow = viewport.topRow
            while True:
                with layout_stage('viewport-scroll'):
                    for window in (copy, original):
                        verify_local_scope()
                        window.ScrollColumn = left_column
                with layout_stage('viewport-readback'):
                    receipt = read_pair(left_column)
                    # VisibleRange can include a clipped last column.
                    if min(receipt.original.rightColumn, receipt.copy_.rightColumn) > viewport.focusColumn:
                        break
                    if left_column == viewport.focusColumn:
                        raise WindowLayoutError("LAYOUT_VIEWPORT_UNVERIFIED")
                # Bound manual/legacy requests with unusually distant origins
                # to the same context budget the normal panel uses.
                left_column = max(left_column + 1, viewport.focusColumn -
                                  capability_int("excelNativeComparison", "contextColumns"))
        finally:
            if synchronized:
                with layout_stage('viewport-sync-restore'):
                    # Never restore an application-wide setting after a third
                    # window joined or a retained target changed.
                    verify_local_scope()
                    if linked_with_extra and not self._three_window_pair(
                            original, copy, expected_original, expected_copy, linked=True):
                        raise WindowLayoutError('LAYOUT_VIEWPORT_SYNC_UNVERIFIED')
                    collection.SyncScrollingSideBySide = True
        with layout_stage('viewport-identity'):
            verify()
        if synchronized:
            # Restoring linked scrolling can move the grid again.
            with layout_stage('viewport-readback'):
                receipt = read_pair(left_column)
                if min(receipt.original.rightColumn, receipt.copy_.rightColumn) <= viewport.focusColumn:
                    raise WindowLayoutError("LAYOUT_VIEWPORT_UNVERIFIED")
        with layout_stage('viewport-final-recheck'):
            verify()
            for (windows, targets), membership, initial_state in zip(scopes, memberships, states):
                if self._viewport_membership(windows, targets) != membership:
                    raise WindowLayoutError('LAYOUT_VIEWPORT_TOPOLOGY_CHANGED')
                if self._viewport_sync_state(windows) != initial_state:
                    raise WindowLayoutError('LAYOUT_VIEWPORT_SYNC_UNVERIFIED')
        return receipt.model_dump(by_alias=True)

    def promote_copy_label(self, original: WindowInfo, copy: WindowInfo, nonce: str):
        """Upgrade a retained legacy copy's label, without rebuilding or changing cells."""
        if (not copy.unsaved or copy.sheet_name != nonce or original.unsaved
                or self.describe(original.key) != original or self.describe(copy.key) != copy):
            raise WindowLayoutError("LAYOUT_COPY_CHANGED")
        children = []
        self.gui.EnumChildWindows(copy.key.hwnd, lambda h, _: children.append(h)
                                  if self.gui.GetClassName(h) == "EXCEL7" else None, None)
        if not children:
            raise WindowLayoutError("LAYOUT_UNAVAILABLE")
        self.com.CoInitialize()
        try:
            book = self._document_workbook(children[0], copy.key)
            if book is None or not self._copy_book_matches(book, copy):
                raise WindowLayoutError("LAYOUT_COPY_CHANGED")
            if self.describe(original.key) != original or self.describe(copy.key) != copy:
                raise WindowLayoutError("LAYOUT_WINDOW_CHANGED")
            self._promote_book_label(book, copy, original.sheet_name, nonce)
        finally:
            self.com.CoUninitialize()

    @staticmethod
    def _promote_book_label(book, expected: WindowInfo, sheet_name: str, nonce: str):
        if expected.sheet_name != nonce or not WindowsExcelWindows._copy_book_matches(book, expected):
            raise WindowLayoutError("LAYOUT_COPY_CHANGED")
        # Add the nonce first. A rename failure retains an identifiable, retryable copy.
        if not expected.review_copy_id:
            book.Names.Add(Name="_EB_ReviewCopyId", RefersTo=f'="{nonce}"', Visible=False)
        if WindowsExcelWindows._book_review_id(book) != nonce:
            raise WindowLayoutError("LAYOUT_COPY_CHANGED")
        book.Sheets.Item(1).Name = sheet_name
        if str(book.Sheets.Item(1).Name) != sheet_name or str(book.Path):
            raise WindowLayoutError("LAYOUT_COPY_CHANGED")

    @staticmethod
    def _archive_review_book(book) -> str:
        # Server-chosen unique path only. Never overwrite or delete a user's file.
        base = application_data_root().resolve()
        root = base / "review-copies"
        root.mkdir(parents=True, exist_ok=True)
        if root.resolve() != root or root.is_symlink():
            raise WindowLayoutError("COPY_ARCHIVE_PATH_UNSAFE")
        directory = root / secrets.token_hex(16)
        directory.mkdir(exist_ok=False)
        path = directory / "review-copy.xlsx"
        book.SaveCopyAs(str(path))
        # A returned COM call is not enough: require a readable XLSX archive.
        with zipfile.ZipFile(path) as package:
            if "xl/workbook.xml" not in package.namelist() or package.testzip() is not None:
                raise WindowLayoutError("COPY_ARCHIVE_INVALID")
        return str(path)

    def close_workbook(self, key: WindowKey, expected: WindowInfo) -> CopyCloseReceipt:
        """Archive then close the SAME verified Workbook, never a window frame.

        SaveCopyAs preserves any extra edits without changing the open book's path.
        Failure to archive or recheck identity leaves the workbook open. Saved-as
        copies belong to the user and are never closed here. No global prompt flags.
        """
        recovery_path = None
        try:
            if self._is_excel(key.hwnd) != key or not expected.unsaved:
                return CopyCloseReceipt(False)
            children: list[int] = []
            self.gui.EnumChildWindows(key.hwnd, lambda h, _: children.append(h)
                                       if self.gui.GetClassName(h) == "EXCEL7" else None, None)
            if not children:
                return CopyCloseReceipt(False)
            self.com.CoInitialize()
            try:
                if any(self._document_metadata(child, key) != expected for child in children):
                    return CopyCloseReceipt(False)
                book = self._document_workbook(children[0], key)
                if book is None or not self._copy_book_matches(book, expected):
                    return CopyCloseReceipt(False)
                recovery_path = self._archive_review_book(book)
                if self._is_excel(key.hwnd) != key or not self._copy_book_matches(book, expected):
                    return CopyCloseReceipt(False, recovery_path)
                book.Close(False)
                getattr(self, '_review_pairs', {}).pop(key, None)
                placements = getattr(self, '_review_placements', {})
                for pair in list(placements):
                    if pair[1] == key:
                        del placements[pair]
                return CopyCloseReceipt(True, recovery_path)
            finally:
                self.com.CoUninitialize()
        except Exception:
            return CopyCloseReceipt(False, recovery_path)

    def saved_review_format(self, original: WindowInfo, request: ExcelSavedReviewFormatRequest, *, live=False):
        """Read scoped format evidence from this window's workbook.

        The client cannot supply a filesystem path. This is neither a recovery
        identity nor permission to read/write another sheet's cell contents.
        """
        from .excel_saved_review_format import read_saved_review_format
        children: list[int] = []
        with format_stage('document-binding'):
            self.gui.EnumChildWindows(original.key.hwnd, lambda h, _: children.append(h)
                                      if self.gui.GetClassName(h) == 'EXCEL7' else None, None)
            self.com.CoInitialize()
        try:
            with format_stage('document-binding'):
                if self.describe(original.key) != original or not children:
                    raise WindowLayoutError('FORMAT_WORKBOOK_CHANGED')
                book = self._document_workbook(children[0], original.key, raise_errors=True)
                if book is None:
                    raise WindowLayoutError('FORMAT_DOCUMENT_UNAVAILABLE')
                if path_hash(str(book.FullName)) != request.workbookPathHash:
                    raise WindowLayoutError('FORMAT_WORKBOOK_CHANGED')
            with format_stage('saved-state-before'):
                if live and (bool(book.Saved) or not str(book.FullName).lower().endswith('.xlsx')):
                    raise WindowLayoutError('FORMAT_SOURCE_CHANGED')
                if not live and not bool(book.Saved):
                    raise WindowLayoutError('FORMAT_SOURCE_NOT_SAVED')
            # Names are metadata only; never open the other worksheet ZIP parts.
            with format_stage('worksheet-binding'):
                matches = [str(book.Worksheets.Item(i).Name) for i in range(1, int(book.Worksheets.Count)+1)
                           if hashlib.sha256(str(book.Worksheets.Item(i).Name).encode('utf-8')).hexdigest() == request.worksheetNameHash]
                if len(matches) != 1:
                    raise WindowLayoutError('FORMAT_SHEET_AMBIGUOUS')
                path = str(book.FullName)
                if live:
                    sheet = book.Worksheets.Item(matches[0])
                    sheet_id = sheet._oleobj_.QueryInterface(self.com.IID_IUnknown)
            if live:
                from .excel_live_review_format import read_live_format
                with format_stage('live-range-read'):
                    result = read_live_format(sheet, request, self.com.DISPATCH_PROPERTYGET)
                with format_stage('saved-state-after'):
                    current = book.Worksheets.Item(matches[0])
                    if (bool(book.Saved) or str(book.FullName) != path or self.describe(original.key) != original
                        or current._oleobj_.QueryInterface(self.com.IID_IUnknown) != sheet_id):
                        raise WindowLayoutError('FORMAT_SOURCE_CHANGED')
                return result
            with format_stage('saved-file-read'):
                result = read_saved_review_format(path, matches[0], request.startRow, request.startColumn,
                                                  request.rowCount, request.columnCount)
            with format_stage('saved-state-after'):
                if not bool(book.Saved) or str(book.FullName) != path or self.describe(original.key) != original:
                    raise WindowLayoutError('FORMAT_SOURCE_CHANGED')
            return result
        finally:
            self.com.CoUninitialize()

    def _document_workbook(self, child: int, key: WindowKey, *, raise_errors=False):
        """取该文档窗口的 **Workbook** COM 对象（`ActiveSheet.Parent`）。

        这条链与 `_window_metadata` 读的是同一批白名单成员，所以它给出的就是
        已被复核过身份的那一本工作簿，而不是"某个活动工作簿"。
        """
        holder: list = []
        visitor = lambda w: holder.append(w) or w
        window = (self._document_window(child, visitor, raise_errors=True) if raise_errors
                  else self._document_window(child, visitor))
        if not holder:
            return None
        return holder[0].ActiveSheet.Parent

    def keys(self) -> list[WindowKey]:
        keys: list[WindowKey] = []
        def visit(hwnd, _):
            key = self._is_excel(hwnd)
            if key:
                keys.append(key)
        self.gui.EnumWindows(visit, None)
        return keys

    def describe(self, key: WindowKey) -> WindowInfo | None:
        if self._is_excel(key.hwnd) != key or not self.gui.IsWindowVisible(key.hwnd):
            return None
        children: list[int] = []
        self.gui.EnumChildWindows(key.hwnd, lambda h, _: children.append(h)
                                   if self.gui.GetClassName(h) == "EXCEL7" else None, None)
        self.com.CoInitialize()
        try:
            observations = []
            for child in children:
                info = self._document_metadata(child, key)
                if info:
                    observations.append(info)
            # Multiple panes are acceptable only if all report the same identity.
            return observations[0] if observations and all(o == observations[0] for o in observations) else None
        finally:
            self.com.CoUninitialize()

    def _document_metadata(self, child: int, key: WindowKey) -> WindowInfo | None:
        return self._document_window(child, lambda window: self._window_metadata(window, key))

    def _document_window(self, child: int, visit, *, raise_errors=False):
        import ctypes as ct
        from ctypes import wintypes as wt
        import uuid
        pointer = ct.c_void_p()
        oleacc = ct.OleDLL("oleacc")
        oleacc.AccessibleObjectFromWindow.argtypes = [wt.HWND, wt.DWORD, ct.c_void_p, ct.POINTER(ct.c_void_p)]
        iid = (ct.c_ubyte * 16).from_buffer_copy(uuid.UUID("00020400-0000-0000-C000-000000000046").bytes_le)
        try:
            # Microsoft documents EXCEL7 + OBJID_NATIVEOM as an Excel Window.
            oleacc.AccessibleObjectFromWindow(child, 0xFFFFFFF0, ct.byref(iid), ct.byref(pointer))
            if not pointer.value:
                if raise_errors:
                    raise WindowLayoutError('FORMAT_DOCUMENT_UNAVAILABLE')
                return None
            dispatch = self.com.ObjectFromAddress(pointer.value, self.com.IID_IDispatch)
            window = self.dynamic.Dispatch(dispatch)
            return visit(window)
        except Exception:
            if raise_errors:
                raise
            return None
        finally:
            # ObjectFromAddress QI adds its own reference. Release the original
            # AccessibleObjectFromWindow reference, including on exceptions.
            if pointer.value:
                table = ct.cast(pointer, ct.POINTER(ct.POINTER(ct.c_void_p))).contents
                ct.WINFUNCTYPE(wt.ULONG, ct.c_void_p)(table[2])(pointer)

    @staticmethod
    def _window_metadata(window, key: WindowKey) -> WindowInfo:
        # Only this whitelist of identity metadata is read. No Range/Cells.
        sheet = window.ActiveSheet
        book = sheet.Parent
        name, folder = str(sheet.Name), str(book.Path)
        full_name = str(book.FullName)
        return WindowInfo(key, path_hash(full_name) if folder else "", hashlib.sha256(name.encode("utf-8")).hexdigest(), name, not folder,
                          WindowsExcelWindows._book_review_id(book))

    def enable_synchronous_comparison(self, original: WindowKey, copy: WindowKey,
                                     original_info: WindowInfo | None = None, copy_info: WindowInfo | None = None,
                                     may_mutate=None) -> str:
        # Native Excel comparison is scoped to one Application, not two processes.
        # Never create another Application, reopen a file, hook or poll scrolling.
        if original.pid != copy.pid:
            return "different_instance"
        if not original_info or not copy_info or self.describe(original) != original_info or self.describe(copy) != copy_info:
            return "unavailable"
        children: dict[int, list[int]] = {}
        for key in (original, copy):
            children[key.hwnd] = []
            self.gui.EnumChildWindows(key.hwnd, lambda h, _, key=key: children[key.hwnd].append(h)
                                      if self.gui.GetClassName(h) == "EXCEL7" else None, None)
        if not all(children.values()):
            return "unavailable"
        self.com.CoInitialize()
        try:
            result = self._document_window(children[original.hwnd][0], lambda left:
                self._document_window(children[copy.hwnd][0], lambda right:
                    self._compare_verified_windows(left, right, original_info, copy_info, may_mutate)))
            return result if result in {"enabled", "unavailable"} else "unavailable"
        finally:
            self.com.CoUninitialize()

    def _compare_verified_windows(self, original, copy, expected_original: WindowInfo, expected_copy: WindowInfo,
                                  may_mutate=None) -> str:
        def require_available():
            if may_mutate is not None and not may_mutate():
                raise WindowLayoutError("LAYOUT_TICKET_UNAVAILABLE")
        def identities_match():
            return (self._is_excel(expected_original.key.hwnd) == expected_original.key
                    and self._is_excel(expected_copy.key.hwnd) == expected_copy.key
                    and int(original.Hwnd) == expected_original.key.hwnd
                    and int(copy.Hwnd) == expected_copy.key.hwnd
                    and self._window_metadata(original, expected_original.key) == expected_original
                    and self._window_metadata(copy, expected_copy.key) == expected_copy)
        if expected_original.key.pid != expected_copy.key.pid or expected_original.unsaved or not expected_copy.unsaved or not identities_match():
            raise WindowLayoutError("LAYOUT_WINDOW_CHANGED")
        collection = original.Application.Windows
        # With a template open, prove both targets are free before forming a pair.
        extra = not self._only_review_windows(collection, expected_original, expected_copy)
        require_available()
        if extra:
            if not self._three_window_pair(original, copy, expected_original, expected_copy, linked=False):
                raise WindowLayoutError("LAYOUT_COMPARISON_AMBIGUOUS")
        caption = str(copy.Caption)
        row, column = int(original.ScrollRow), int(original.ScrollColumn)
        if not caption or row < 1 or column < 1 or not identities_match():
            raise WindowLayoutError("LAYOUT_WINDOW_CHANGED")
        if extra and int(collection.Item(caption).Hwnd) != expected_copy.key.hwnd:
            raise WindowLayoutError("LAYOUT_COPY_AMBIGUOUS")
        require_available()
        copy.ScrollRow, copy.ScrollColumn = row, column
        require_available()
        original.Activate()
        require_available()
        if not extra and not self._only_review_windows(collection, expected_original, expected_copy):
            raise WindowLayoutError("LAYOUT_COMPARISON_AMBIGUOUS")
        if extra and (not self._three_window_pair(original, copy, expected_original, expected_copy, linked=False) or
                      int(collection.Item(caption).Hwnd) != expected_copy.key.hwnd):
            raise WindowLayoutError("LAYOUT_COMPARISON_AMBIGUOUS")
        require_available()
        accepted = collection.CompareSideBySideWith(caption)
        if not isinstance(accepted, (bool, int)) or not accepted:
            return "unavailable"
        if not identities_match():
            raise WindowLayoutError("LAYOUT_WINDOW_CHANGED")
        if extra:
            pair = (expected_original.key, expected_copy.key)
            self._linked_pairs[pair] = (expected_original.workbook_hash, expected_copy.review_copy_id)
            if not self._three_window_pair(original, copy, expected_original, expected_copy, linked=True):
                self._linked_pairs.pop(pair, None)
                return "unavailable"
        elif not self._only_review_windows(collection, expected_original, expected_copy):
            raise WindowLayoutError("LAYOUT_COMPARISON_AMBIGUOUS")
        require_available()
        collection.SyncScrollingSideBySide = True
        if not self._viewport_sync_state(collection):
            return "unavailable"
        if (int(original.ScrollRow), int(original.ScrollColumn)) != (int(copy.ScrollRow), int(copy.ScrollColumn)):
            return "unavailable"
        return "enabled"

    def client_width_css_px(self, key: WindowKey) -> float:
        import ctypes as ct
        from ctypes import wintypes as wt
        user = ct.WinDLL("user32", use_last_error=True)
        user.SetThreadDpiAwarenessContext.argtypes = [ct.c_void_p]
        user.SetThreadDpiAwarenessContext.restype = ct.c_void_p
        user.GetDpiForWindow.argtypes, user.GetDpiForWindow.restype = [wt.HWND], ct.c_uint
        user.GetClientRect.argtypes, user.GetClientRect.restype = [wt.HWND, ct.POINTER(wt.RECT)], wt.BOOL
        previous = user.SetThreadDpiAwarenessContext(ct.c_void_p(-4))
        if not previous:
            raise WindowLayoutError("LAYOUT_DPI_UNAVAILABLE")
        try:
            if self._is_excel(key.hwnd) != key or not self.gui.IsWindowVisible(key.hwnd) or self.gui.IsIconic(key.hwnd):
                raise WindowLayoutError("LAYOUT_WINDOW_CHANGED")
            rect, dpi = wt.RECT(), user.GetDpiForWindow(key.hwnd)
            if not dpi or not user.GetClientRect(key.hwnd, ct.byref(rect)) or rect.right <= rect.left:
                raise WindowLayoutError("LAYOUT_SIZE_UNAVAILABLE")
            return (rect.right - rect.left) * 96 / dpi
        finally:
            user.SetThreadDpiAwarenessContext(previous)

    def work_area_width_css_px(self, key: WindowKey) -> float:
        """The whole monitor work area (taskbar excluded) in 96-DPI logical pixels.

        This is the single shared reference for the AI pane fraction on both hosts,
        so it must NOT be a single document window's client width.
        """
        import ctypes as ct
        from ctypes import wintypes as wt
        user = ct.WinDLL("user32", use_last_error=True)
        user.SetThreadDpiAwarenessContext.argtypes = [ct.c_void_p]
        user.SetThreadDpiAwarenessContext.restype = ct.c_void_p
        user.GetDpiForWindow.argtypes, user.GetDpiForWindow.restype = [ct.c_void_p], ct.c_uint
        previous = user.SetThreadDpiAwarenessContext(ct.c_void_p(-4))
        if not previous:
            raise WindowLayoutError("LAYOUT_DPI_UNAVAILABLE")
        try:
            if self._is_excel(key.hwnd) != key:
                raise WindowLayoutError("LAYOUT_WINDOW_CHANGED")
            dpi = user.GetDpiForWindow(key.hwnd)
            if not dpi:
                raise WindowLayoutError("LAYOUT_SIZE_UNAVAILABLE")
            monitor = self.api.MonitorFromWindow(key.hwnd, self.con.MONITOR_DEFAULTTONEAREST)
            left, _, right, _ = self.api.GetMonitorInfo(monitor)["Work"]
            if right - left <= 0:
                raise WindowLayoutError("LAYOUT_SIZE_UNAVAILABLE")
            return (right - left) * 96 / dpi
        finally:
            user.SetThreadDpiAwarenessContext(previous)

    @staticmethod
    def _visible_rect(hwnd: int) -> tuple[int, int, int, int]:
        import ctypes as ct
        from ctypes import wintypes as wt
        dwm = ct.WinDLL("dwmapi")
        dwm.DwmGetWindowAttribute.argtypes = [wt.HWND, wt.DWORD, ct.c_void_p, wt.DWORD]
        dwm.DwmGetWindowAttribute.restype = ct.c_long
        rect = wt.RECT()
        if dwm.DwmGetWindowAttribute(hwnd, 9, ct.byref(rect), ct.sizeof(rect)) != 0:
            raise WindowLayoutError("LAYOUT_VISIBLE_FRAME_UNAVAILABLE")
        return rect.left, rect.top, rect.right, rect.bottom

    def position_pair(self, original: WindowKey, copy: WindowKey,
                      original_info: WindowInfo | None = None, copy_info: WindowInfo | None = None,
                      may_mutate=None, *, occupied_pane_width: int | None = None) -> ExcelReviewLayoutResult:
        import ctypes as ct
        # The background service must use the original monitor's physical DPI.
        user = ct.WinDLL("user32", use_last_error=True)
        user.SetThreadDpiAwarenessContext.argtypes = [ct.c_void_p]
        user.SetThreadDpiAwarenessContext.restype = ct.c_void_p
        user.GetDpiForWindow.argtypes = [ct.c_void_p]
        user.GetDpiForWindow.restype = ct.c_uint
        previous = user.SetThreadDpiAwarenessContext(ct.c_void_p(-4))
        if not previous:
            raise WindowLayoutError("LAYOUT_DPI_UNAVAILABLE")
        placements = {}
        started_moving = False
        try:
            if self._is_excel(original.hwnd) != original or self._is_excel(copy.hwnd) != copy:
                raise WindowLayoutError("LAYOUT_WINDOW_CHANGED")
            monitor = self.api.MonitorFromWindow(original.hwnd, self.con.MONITOR_DEFAULTTONEAREST)
            x, y, right, bottom = self.api.GetMonitorInfo(monitor)["Work"]
            width, height = right - x, bottom - y
            dpi = user.GetDpiForWindow(original.hwnd)
            # Single source of truth for the outer split: the shared copy fraction.
            # The AI pane fraction is applied by the frontend against this same work area.
            fraction = 1.0 - capability_float("reviewPaneSizing", "reviewCopyWidthFraction")
            gap = int(round(capability_float("excelWindowLayout", "windowGapDip") * dpi / 96))
            if not dpi or not 0 < fraction < 1 or height <= 0 or gap < 0 or width <= gap:
                raise WindowLayoutError("LAYOUT_SIZE_UNAVAILABLE")
            original_width = int((width - gap) * fraction)
            if occupied_pane_width is not None:
                # Reserve the occupied width on the right while leaving equal space
                # for both grids. The actual viewport is re-read after these moves.
                if (not original_info or not copy_info or not copy_info.review_copy_id
                        or original.pid != copy.pid or any(self.gui.IsIconic(key.hwnd) for key in (original, copy))):
                    raise WindowLayoutError("LAYOUT_WINDOW_CHANGED")
                pane_pixels = round(occupied_pane_width * dpi / 96)
                minimum = round(capability_int("reviewPaneSizing", "reviewSheetMinWidthCssPx") * dpi / 96)
                usable = width - gap - pane_pixels
                if not 0 < pane_pixels <= (width - gap) // 2 or usable // 2 < minimum:
                    raise WindowLayoutError("LAYOUT_SIZE_UNAVAILABLE")
                original_width = pane_pixels + usable - usable // 2
            copy_width = width - gap - original_width
            if original_width <= 0 or copy_width <= 0:
                raise WindowLayoutError("LAYOUT_SIZE_UNAVAILABLE")
            # Review copy LEFT; original RIGHT, equal halves by default.
            # The verified compact-review path hides the AI pane before layout.
            # Targets describe VISIBLE frames, not invisible Win32 resize borders.
            targets = {original.hwnd: (right - original_width, y, right, bottom),
                       copy.hwnd: (x, y, x + copy_width, bottom)}
            for key in (original, copy):
                placements[key.hwnd] = self.gui.GetWindowPlacement(key.hwnd)
            if not hasattr(self, '_review_placements'):
                self._review_placements = {}
            # Every sheet copy shares the original window's pre-review placement.
            # A later copy must not save the already split frame as the normal size.
            baseline = placements[original.hwnd]
            if original_info and copy_info and copy_info.review_copy_id:
                if self.describe(original) != original_info or self.describe(copy) != copy_info:
                    raise WindowLayoutError('LAYOUT_WINDOW_CHANGED')
                if may_mutate is not None:  # Only arrange owns a freshly prepared ticket.
                    for previous_key, (source_hash, previous_copy) in self._review_pairs.items():
                        if (source_hash != original_info.workbook_hash or
                                (original, previous_key) not in self._review_placements):
                            continue
                        live = self.describe(previous_key)
                        if live and live.unsaved and live.review_copy_id == previous_copy.review_copy_id:
                            previous = ReviewPlacement(self._window_props, original_info, live).read()
                            if previous is not None and not self.gui.IsIconic(previous_key.hwnd):
                                baseline = previous
                                break
                    baseline = ReviewPlacement(self._window_props, original_info, copy_info).capture(baseline)
                elif self.restore_arranged_owner(original_info, copy_info):
                    baseline = self._review_placements[(original, copy)]
                else:
                    raise WindowLayoutError('LAYOUT_ORIGINAL_PLACEMENT_MISSING')
            else:
                # Older, sheet-scoped layout callers have no window-lifetime receipt.
                baseline = next((saved for (source, _), saved in self._review_placements.items()
                                 if source == original), baseline)
            self._review_placements[(original, copy)] = baseline
            if not hasattr(self, '_review_pairs'):
                self._review_pairs = {}
            if original_info and copy_info:
                self._review_pairs[copy] = (original_info.workbook_hash, copy_info)
            started_moving = True  # CompareSideBySideWith can itself move the two windows.
            synchronous_scrolling = ("unavailable" if occupied_pane_width is not None else
                                     self.enable_synchronous_comparison(original, copy, original_info, copy_info, may_mutate))
            for key in (original, copy):
                if self._is_excel(key.hwnd) != key:
                    raise WindowLayoutError("LAYOUT_WINDOW_CHANGED")
                if original_info is not None and (self.describe(original) != original_info or self.describe(copy) != copy_info):
                    raise WindowLayoutError("LAYOUT_WINDOW_CHANGED")
                if may_mutate is not None and not may_mutate():
                    raise WindowLayoutError("LAYOUT_TICKET_UNAVAILABLE")
                left, top, edge, down = targets[key.hwnd]
                self.gui.ShowWindow(key.hwnd, self.con.SW_RESTORE)
                raw, visible = self.gui.GetWindowRect(key.hwnd), self._visible_rect(key.hwnd)
                if visible[2] <= visible[0] or visible[3] <= visible[1]:
                    raise WindowLayoutError("LAYOUT_VISIBLE_FRAME_UNAVAILABLE")
                insets = tuple(v-r for v, r in zip(visible, raw))
                max_inset = capability_float("excelWindowLayout", "maxFrameInsetDip") * dpi / 96
                if any(abs(inset) > max_inset for inset in insets):
                    raise WindowLayoutError("LAYOUT_VISIBLE_FRAME_UNAVAILABLE")
                target_raw = tuple(v-inset for v, inset in zip((left, top, edge, down), insets))
                rx, ry, rr, rb = target_raw
                if may_mutate is not None and not may_mutate():
                    raise WindowLayoutError("LAYOUT_TICKET_UNAVAILABLE")
                self.gui.SetWindowPos(key.hwnd, self.con.HWND_TOP, rx, ry, rr-rx, rb-ry,
                                      self.con.SWP_NOACTIVATE | self.con.SWP_NOOWNERZORDER)
            tolerance = capability_int("excelWindowLayout", "positionTolerancePixels")
            for hwnd, target in targets.items():
                if any(abs(a-b) > tolerance for a, b in zip(self._visible_rect(hwnd), target)):
                    raise WindowLayoutError("LAYOUT_POSITION_UNVERIFIED")
            # A versioned receipt comes from verified native geometry, not the
            # HTTP handler assuming that any successful call used the new order.
            if self._is_excel(original.hwnd) != original or self._is_excel(copy.hwnd) != copy:
                raise WindowLayoutError("LAYOUT_WINDOW_CHANGED")
            if original_info is not None and (self.describe(original) != original_info or self.describe(copy) != copy_info):
                raise WindowLayoutError("LAYOUT_WINDOW_CHANGED")
            actual_original = self._visible_rect(original.hwnd)
            actual_copy = self._visible_rect(copy.hwnd)
            if actual_copy[2] > actual_original[0] or actual_copy[0] >= actual_original[0]:
                raise WindowLayoutError("LAYOUT_POSITION_UNVERIFIED")
            return ExcelReviewLayoutResult(status="arranged", layoutVersion=3, copySide="left", originalSide="right",
                                           synchronousScrolling=synchronous_scrolling)
        except Exception:
            # Best effort restore, ONLY while original handles still belong to
            # the same processes. A partial layout must never look successful.
            for key in (original, copy):
                if started_moving and key.hwnd in placements and self._is_excel(key.hwnd) == key:
                    try:
                        self.gui.SetWindowPlacement(key.hwnd, placements[key.hwnd])
                    except Exception:
                        pass
            raise WindowLayoutError("LAYOUT_POSITION_FAILED") from None
        finally:
            if previous:
                user.SetThreadDpiAwarenessContext(previous)


excel_window_layout = ExcelWindowLayout()
