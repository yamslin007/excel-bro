"""Origin-bound UI leases for the native comparison strip. No workbook writes."""
from __future__ import annotations

import time
import uuid
from dataclasses import dataclass

from .capabilities import capability_int
from .excel_window_layout import ExcelWindowLayout, WindowInfo, WindowLayoutError
from .models import ExcelReviewLayoutPrepareRequest


@dataclass
class _Lease:
    origin: str
    expires: float
    request: ExcelReviewLayoutPrepareRequest
    original: WindowInfo
    copy: WindowInfo


class ExcelReviewStrip:
    def __init__(self, layout: ExcelWindowLayout, clock=time.monotonic):
        self.layout, self.clock = layout, clock
        self.leases: dict[str, _Lease] = {}

    def open(self, request: ExcelReviewLayoutPrepareRequest, origin: str):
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
            # Native component independently checks the pair again during mounting.
            self.leases[session] = _Lease(origin, self.clock() + capability_int('nativeReviewStrip', 'sessionTtlSeconds'),
                                          request.model_copy(deep=True), original, copy)
            return {'protocolVersion': 1, 'session': session, 'state': state}

    def command(self, session: str, origin: str, action: str):
        with self.layout._lock:
            lease = self.leases.get(session)
            if not lease or lease.origin != origin or lease.expires <= self.clock() or action not in {'state', 'close'}:
                raise WindowLayoutError('STRIP_SESSION_MISMATCH')
            native = self.layout._native()
            original = native.describe(lease.original.key)
            # Tabs may differ after entering comparison. Window ownership does not.
            if not self.layout._original_workbook(original, lease.request):
                raise WindowLayoutError('STRIP_OWNER_CHANGED')
            if action == 'state':
                copies = [native.describe(key) for key in native.keys()]
                copies = [v for v in copies if self.layout._copy_for_close(v, lease.request)]
                if len(copies) != 1 or copies[0].key != lease.copy.key:
                    raise WindowLayoutError('STRIP_OWNER_CHANGED')
            state = native.review_strip(action, original, lease.copy, session)
            if state not in {'ready', 'exit_requested', 'closed', 'expired', 'unavailable'}:
                raise WindowLayoutError('STRIP_INVALID_RESPONSE')
            if action == 'close':
                del self.leases[session]
            else:
                lease.expires = self.clock() + capability_int('nativeReviewStrip', 'sessionTtlSeconds')
            return {'protocolVersion': 1, 'session': session, 'state': state}
