"""Origin-bound UI leases for the native comparison strip. No workbook writes."""
from __future__ import annotations

import logging
import re
import time
import uuid
from dataclasses import dataclass

from .capabilities import capability_int
from .excel_window_layout import (ExcelWindowLayout, WindowInfo, WindowLayoutError, same_window_owner,
                                  window_facts)
from .models import ExcelReviewLayoutPrepareRequest

logger = logging.getLogger(__name__)


def ensure_native_review_strip_registration() -> dict:
    """补齐按用户 COM 登记。尽力而为：失败只记一行，不改变缺项的结论。

    必须在布局锁**之外**调用：写登记会起一次 PowerShell，锁内做会把 500 ms
    一次的状态轮询一起堵住。
    """
    try:
        from .native_review_strip_registration import ensure_registration
        return ensure_registration()
    except Exception as exc:  # noqa: BLE001 - 修复不能挡住原有报错路径
        logger.warning('native_review_strip registration=failed error=%s', type(exc).__name__)
        return {'state': 'failed'}


@dataclass
class _Lease:
    origin: str
    expires: float
    request: ExcelReviewLayoutPrepareRequest
    original: WindowInfo
    copy: WindowInfo
    # 本次对比的表清单（条上显示、可切）。空 = 单表任务，条上没有导航。
    sheets: tuple[str, ...] = ()
    selected: str = ''

    def sheet_at(self, index: int) -> str | None:
        return self.sheets[index] if 0 <= index < len(self.sheets) else None


def sheets_packet(names) -> str:
    """`"<len>:<name>"` 连写 —— 与组件 `SheetNames.Parse` 同一份格式。

    **一份判据两处实现会漂移**，所以格式只在这里定义一次、C# 只做逐字校验；
    两端各有用例钉住同一个字符串（`test_sheets_packet_matches_the_component_wire_format`
    与 `ControlTests` 的 `SheetNames.Encode` 期望）。
    """
    return ''.join(f'{len(name)}:{name}' for name in names)


class ExcelReviewStrip:
    def __init__(self, layout: ExcelWindowLayout, clock=time.monotonic):
        self.layout, self.clock = layout, clock
        self.leases: dict[str, _Lease] = {}

    def open(self, request: ExcelReviewLayoutPrepareRequest, origin: str):
        # 宿主只在启动时按登记列出加载项，之后 Update() 只新增、不找回；登记不全
        # 就是静默少一项。先补登记（在布局锁之外，最多起一次 PowerShell），再进
        # 布局与发现流程。补不动不影响下面的既有报错路径。
        repair = ensure_native_review_strip_registration()
        if repair.get('state') in {'repaired', 'incomplete', 'failed'}:
            logger.info('native_review_strip registration=%s gaps=%s',
                        repair.get('state'), repair.get('gapsBefore'))
        sheets = tuple(getattr(request, 'sheets', ()) or ())
        selected = str(getattr(request, 'selected', '') or '')
        with self.layout._lock:
            self.leases = {k: v for k, v in self.leases.items() if v.expires > self.clock()}
            if len(self.leases) >= capability_int('nativeReviewStrip', 'maxSessions'):
                raise WindowLayoutError('STRIP_BUSY')
            native = self.layout._native()
            observations = [native.describe(key) for key in native.keys()]
            originals = [v for v in observations if self.layout._original(v, request)]
            copies = [v for v in observations if v and v.unsaved and self.layout._copy(v, request)]
            if request.copyIdentityVersion != 2 or len(originals) != 1 or len(copies) != 1:
                raise WindowLayoutError('STRIP_PAIR_AMBIGUOUS')
            original, copy = originals[0], copies[0]
            if original.key.pid != copy.key.pid or any(v.original.key == original.key for v in self.leases.values()):
                raise WindowLayoutError('STRIP_BUSY')
            session = str(uuid.uuid4())
            if native.describe(original.key) != original or native.describe(copy.key) != copy:
                raise WindowLayoutError('STRIP_OWNER_CHANGED')
            state = native.review_strip('open', original, copy, session)
            if state != 'ready':
                raise WindowLayoutError('STRIP_NOT_READY')
            if native.describe(original.key) != original or native.describe(copy.key) != copy:
                try:
                    native.review_strip('close', original, copy, session)
                except Exception:
                    pass  # Native lease expires independently; never touch workbook contents.
                raise WindowLayoutError('STRIP_OWNER_CHANGED')
            lease = _Lease(origin, self.clock() + capability_int('nativeReviewStrip', 'sessionTtlSeconds'),
                           request.model_copy(deep=True), original, copy, sheets, selected)
            # 多表任务：条上要显示「第几张 / 共几张」并且能切。失败就当挂不上 ——
            # 条显示了一张、实际对比的是另一张，比没有条更难查。
            if len(sheets) > 1:
                try:
                    native.review_strip('configure', original, copy, session,
                                        (sheets_packet(sheets), sheets.index(selected) if selected in sheets else 0))
                except Exception:
                    try:
                        native.review_strip('close', original, copy, session)
                    except Exception:
                        pass
                    raise
            # Native component independently checks the pair again during mounting.
            self.leases[session] = lease
            return {'protocolVersion': 1, 'session': session, 'state': state,
                    'comparisonSheet': selected or None}

    def configure(self, session: str, origin: str, sheets, selected: str):
        """宿主回执：两侧已经切到 `selected`。

        清单必须与租约里那份逐字相同 —— 换表 ≠ 换清单；`selected` 必须是清单里的名字，
        也必须是用户刚点的那一张（组件自己也会拒其它回执，这里先给出一句能读的话）。
        """
        with self.layout._lock:
            lease = self._lease(session, origin)
            names = tuple(sheets)
            if lease.sheets and names != lease.sheets:
                raise WindowLayoutError('STRIP_SHEET_SCOPE_CHANGED', {
                    'stage': 'configure', 'lease_sheets': len(lease.sheets), 'sent_sheets': len(names)})
            if selected not in names:
                raise WindowLayoutError('STRIP_SHEET_SCOPE_CHANGED', {'stage': 'configure'})
            native = self.layout._native()
            original = native.describe(lease.original.key)
            if not self.layout._original_workbook(original, lease.request):
                raise WindowLayoutError('STRIP_OWNER_CHANGED', {
                    'stage': 'configure-owner', 'original': window_facts(original, lease.original)})
            state = native.review_strip('configure', original, lease.copy, session,
                                        (sheets_packet(names), names.index(selected)))
            if state != 'ready':
                raise WindowLayoutError('STRIP_NOT_READY', {'stage': 'configure', 'state': state})
            lease.sheets = names
            lease.selected = selected
            lease.expires = self.clock() + capability_int('nativeReviewStrip', 'sessionTtlSeconds')
            return {'protocolVersion': 1, 'session': session, 'state': state, 'comparisonSheet': selected}

    def _lease(self, session: str, origin: str) -> _Lease:
        lease = self.leases.get(session)
        if not lease or lease.origin != origin or lease.expires <= self.clock():
            raise WindowLayoutError('STRIP_SESSION_MISMATCH')
        return lease

    def command(self, session: str, origin: str, action: str):
        with self.layout._lock:
            lease = self.leases.get(session)
            if not lease or lease.origin != origin or lease.expires <= self.clock() or action not in {'state', 'close'}:
                raise WindowLayoutError('STRIP_SESSION_MISMATCH')
            native = self.layout._native()
            original = native.describe(lease.original.key)
            # Tabs may differ after entering comparison. Window ownership does not.
            if not self.layout._original_workbook(original, lease.request):
                raise WindowLayoutError('STRIP_OWNER_CHANGED', {
                    'stage': 'lease-owner', 'action': action,
                    'original': window_facts(original, lease.original)})
            if action == 'state':
                observed = [native.describe(key) for key in native.keys()]
                copies = [v for v in observed if self.layout._copy_for_close(v, lease.request)]
                if len(copies) != 1 or copies[0].key != lease.copy.key:
                    # 「找不到副本」与「副本被换掉」是两件事：留痕要分清窗口数与副本字段。
                    raise WindowLayoutError('STRIP_OWNER_CHANGED', {
                        'stage': 'lease-copy', 'action': action, 'windows': len(observed),
                        'copy_candidates': len(copies),
                        'copy': window_facts(copies[0] if copies else None, lease.copy)})
            state = native.review_strip(action, original, lease.copy, session)
            requested = None
            match = re.fullmatch(r'navigate:([0-9]+)', str(state))
            if match:
                # 条只报告「用户点了第几张」；切表由仍持有已核实视图的前端执行
                # （它要重算并复核两侧视口），所以这里不改状态、也不假装已切。
                index = int(match.group(1))
                requested = lease.sheet_at(index)
                if requested is None:
                    raise WindowLayoutError('STRIP_SHEET_SCOPE_CHANGED', {
                        'stage': 'navigate', 'index': index, 'lease_sheets': len(lease.sheets)})
                state = 'ready'
            if state not in {'ready', 'exit_requested', 'closed', 'expired', 'unavailable'}:
                raise WindowLayoutError('STRIP_INVALID_RESPONSE')
            if action == 'close':
                del self.leases[session]
            else:
                lease.expires = self.clock() + capability_int('nativeReviewStrip', 'sessionTtlSeconds')
            result = {'protocolVersion': 1, 'session': session, 'state': state}
            if requested is not None:
                result['requestedSheet'] = requested
            return result
