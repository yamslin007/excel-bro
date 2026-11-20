"""WPS-only, volatile native authorization and one-cell literal transaction.

The owner runs on one dedicated STA. References never leave that STA or enter a
recovery package. Every operation verifies membership, then uses the retained
objects exclusively. No arbitrary host script/macro or name-based rebinding.
"""
from __future__ import annotations

import hashlib
import json
import logging
import math
import queue
import re
import secrets
import threading
import time
import uuid
from concurrent.futures import Future
from dataclasses import dataclass
from typing import Any, Callable

from .models import AnalysisPlan
from .capabilities import capability_int, capabilities
from .wps_session_marks import SessionReviewMarks

logger=logging.getLogger(__name__)


class NativeSessionError(Exception):
    def __init__(self, code: str):
        self.code = code
        super().__init__(code)


def _fingerprint(value: Any, formula: Any, has_formula: bool) -> str:
    return hashlib.sha256(json.dumps([value, formula, has_formula], ensure_ascii=False, sort_keys=True,
                                    allow_nan=False).encode()).hexdigest()

def _matches(a, b):
    return _fingerprint(*a)==_fingerprint(*b)


def _scalar(value: Any) -> Any:
    if isinstance(value, (tuple, list)):
        if len(value) != 1:
            raise NativeSessionError("SESSION_CELL_SHAPE")
        return _scalar(value[0])
    if value is None or isinstance(value, (str, bool, int)):
        return value
    if isinstance(value, float) and math.isfinite(value):
        return value
    raise NativeSessionError("SESSION_CELL_TYPE")


class BoundLiteralSession(SessionReviewMarks):
    """A session object must be constructed and used on its owner's STA only."""

    def __init__(self, application: Any, workbook: Any, sheets: dict[str, Any],
                 same: Callable[[Any, Any], bool], alive: threading.Event):
        self.application, self.workbook, self.sheets = application, workbook, dict(sheets)
        self.same, self.alive = same, alive
        self.thread = threading.get_ident()
        self.state = "authorized"
        self.cell = None
        self.sheet = None
        self.plan: AnalysisPlan | None = None
        self.before: tuple[Any, Any, bool] | None = None
        self.after: tuple[Any, Any, bool] | None = None
        self.write_calls = self.restore_calls = 0
        self.before_copy = None
        self.invalid = False
        self.expires = time.monotonic()+capability_int('wpsNativeSession','maxSessionSeconds')
        self.copy_sheet = self.copy_cell = self.original_window = self.copy_window = None
        self.component = None
        self.comparison_nonce = None
        self.panel_comparing = False
        # Read-only identities of pre-existing hidden books, never write targets.
        # None until the first before-copy preflight. Not persisted or rebound.
        self.parked_books = None
        self.diagnostic_id = None
        self.native_binding = {}

    def verify(self) -> None:
        if threading.get_ident() != self.thread:
            raise NativeSessionError("SESSION_WRONG_THREAD")
        if self.invalid or not self.alive.is_set() or time.monotonic()>self.expires:
            raise NativeSessionError("SESSION_EXPIRED")
        try:
            books = self.application.Workbooks
            if sum(self.same(books.Item(i), self.workbook) for i in range(1, int(books.Count)+1)) != 1:
                raise NativeSessionError("SESSION_BOOK_REPLACED")
            collection = self.workbook.Worksheets
            live = [collection.Item(i) for i in range(1, int(collection.Count)+1)]
            for held in self.sheets.values():
                if sum(self.same(current, held) for current in live) != 1 or not self.same(held.Parent, self.workbook):
                    raise NativeSessionError("SESSION_SHEET_REPLACED")
            if self.cell is not None and not self.same(self.cell.Parent, self.sheet):
                raise NativeSessionError("SESSION_RANGE_REPLACED")
            if self.parked_books is not None:
                expected = [self.workbook, *(book for book, _ in self.parked_books)]
                if self.before_copy is not None: expected.append(self.before_copy)
                current = [books.Item(i) for i in range(1, int(books.Count)+1)]
                if len(current)!=len(expected) or any(sum(self.same(book, held) for book in current)!=1 for held in expected):
                    raise NativeSessionError('SESSION_BACKGROUND_BOOKS_CHANGED')
                for book, held_window in self.parked_books:
                    windows=book.Windows
                    if (int(windows.Count)!=1 or not self.same(windows.Item(1),held_window)
                        or held_window.Visible is not False):
                        raise NativeSessionError('SESSION_BACKGROUND_BOOKS_CHANGED')
        except NativeSessionError:
            self.invalid = True
            raise
        except Exception as exc:
            self.invalid = True
            raise NativeSessionError("SESSION_NATIVE_UNAVAILABLE") from exc

    def _read(self) -> tuple[Any, Any, bool]:
        self.verify()
        # Retained Range: NEVER resolve by sheet name/index after verification.
        has_formula=self.cell.HasFormula
        if type(has_formula) is not bool:raise NativeSessionError('SESSION_FORMULA_KIND_UNKNOWN')
        result = (_scalar(self.cell.Value2), _scalar(self.cell.Formula),has_formula)
        self.verify()
        return result

    def prepare(self, plan: AnalysisPlan, trusted_literal: bool) -> dict[str, Any]:
        self.verify()
        caps=capabilities()
        if (not caps['wpsWrite']['enabled'] or 'writeValues' not in caps['wpsWrite']['allowedActions']
            or 'writeValues' not in caps['wpsNativeSession']['allowedActions']
            or capability_int('wpsNativeSession','maxCells')<1):
            raise NativeSessionError('SESSION_CAPABILITY_DISABLED')
        if self.state != "authorized":
            raise NativeSessionError("SESSION_ALREADY_PREPARED")
        if not trusted_literal or plan.localResultRef or len(plan.actions) != 1:
            raise NativeSessionError("SESSION_LITERAL_ONLY")
        action = plan.actions[0]
        if action.type != "writeValues" or action.sheet not in self.sheets:
            raise NativeSessionError("SESSION_SCOPE")
        # Initial release is deliberately one cell; no industry/data literals.
        match = re.fullmatch(r"\$?([A-Za-z]{1,3})\$?([1-9][0-9]{0,6})(?::\$?\1\$?\2)?", action.range)
        if not match or len(action.values) != 1 or len(action.values[0]) != 1:
            raise NativeSessionError("SESSION_SINGLE_CELL_ONLY")
        col = 0
        for char in match[1].upper():
            col = col * 26 + ord(char)-64
        if col > 16384 or int(match[2]) > 1048576:
            raise NativeSessionError("SESSION_CELL_BOUNDS")
        expected = _scalar(action.values[0][0])
        if isinstance(expected, str) and expected.startswith(("=", "+", "-", "@")):
            raise NativeSessionError("SESSION_LITERAL_FORMULA_AMBIGUOUS")
        self.sheet = self.sheets[action.sheet]
        self.cell = self.sheet.Range(action.range)  # only from retained authorized sheet
        self.verify()
        if self.workbook.ReadOnly is not False or self.sheet.ProtectContents is not False or self.cell.MergeCells is not False:
            raise NativeSessionError("SESSION_NOT_WRITABLE")
        self.before = self._read()
        if (not self.before[2] and isinstance(self.before[0],str) and self.before[0].startswith(('=','+','-','@'))):
            raise NativeSessionError('SESSION_RESTORE_TEXT_AMBIGUOUS')
        self._capture_before_copy(action.range)
        self.plan = plan.model_copy(deep=True)
        self.state = "prepared"
        return {"state": self.state, "beforeValue": self.before[0], "beforeFormula": self.before[1],
                "snapshotFingerprint": _fingerprint(*self.before), "writeCalls": self.write_calls}

    def _capture_book_context(self):
        self.verify()
        windows=self.workbook.Windows
        original_count=int(windows.Count)
        if original_count!=1:
            self._reject_book_context('original_window_count', originalWindows=original_count)
        original_window=windows.Item(1)
        collection=self.application.Workbooks
        count=int(collection.Count)
        limit=capability_int('wpsNativeSession','maxParkedBooks')
        if count>limit+1:
            self._reject_book_context('book_count_limit', books=count, maxParkedBooks=limit)
        parked=[]
        for i in range(1,count+1):
            book=collection.Item(i)
            if self.same(book,self.workbook):continue
            views=book.Windows
            view_count=int(views.Count)
            if view_count!=1:
                self._reject_book_context('background_window_count', books=count, backgroundOrdinal=i,
                                          backgroundWindows=view_count)
            view=views.Item(1)
            visible=view.Visible
            if visible is not False:
                # Preserve the exact existing predicate. Do not coerce 0/unknown into False.
                self._reject_book_context('background_visible', books=count, backgroundOrdinal=i,
                                          visibilityType=type(visible).__name__,
                                          visibility=visible if type(visible) in (bool,int) else None)
            parked.append((book,view))
        self.original_window=original_window
        self.parked_books=parked
        self.verify()

    def _reject_book_context(self, reason, **observed):
        # Fixed reasons/numeric metadata only: no names, paths, cell values or COM exception text.
        logger.info('wps_book_context_rejected session=%s binding=%s reason=%s observed=%s',
                    self.diagnostic_id, json.dumps(self.native_binding,sort_keys=True), reason,
                    json.dumps(observed,sort_keys=True))
        raise NativeSessionError('SESSION_COMPARISON_OTHER_BOOKS')

    def _capture_before_copy(self, address):
        # A real native before-copy, created BEFORE the only business setter.
        # Copying has no write authority over the original and is never used to
        # rebind the original authorization.
        self._capture_book_context()
        self.sheet.Copy()
        copy=self.application.ActiveWorkbook
        if (self.same(copy,self.workbook) or any(self.same(copy,book) for book,_ in self.parked_books)
            or int(copy.Worksheets.Count)!=1 or bool(copy.Saved)):
            raise NativeSessionError('SESSION_BEFORE_COPY_UNVERIFIED')
        self.before_copy=copy
        self.verify()
        self.copy_sheet=copy.Worksheets.Item(1)
        self.copy_cell=self.copy_sheet.Range(address)
        if not _matches((_scalar(self.copy_cell.Value2),_scalar(self.copy_cell.Formula),self.copy_cell.HasFormula),self.before):
            raise NativeSessionError('SESSION_BEFORE_COPY_CHANGED')
        self.copy_window=copy.Windows.Item(1)
        self.copy_window.Visible=False
        self.original_window.Activate()
        if not _matches(self._read(),self.before):raise NativeSessionError('SESSION_BEFORE_CHANGED')

    def commit(self) -> dict[str, Any]:
        self.verify()
        if self.state == "verified":
            return self.inspect()  # never repeat an ambiguous/ack-lost write
        if self.state != "prepared" or self.plan is None or self.before is None:
            raise NativeSessionError("SESSION_NOT_PREPARED")
        if not _matches(self._read(), self.before):
            raise NativeSessionError("SESSION_BEFORE_CHANGED")
        if self.workbook.ReadOnly is not False or self.sheet.ProtectContents is not False or self.cell.MergeCells is not False:
            raise NativeSessionError("SESSION_NOT_WRITABLE")
        self.verify()
        self.state = "applying"  # an exception after this point never auto retries
        self.write_calls += 1
        self.cell.Value2 = self.plan.actions[0].values[0][0]
        self.after = self._read()
        expected = self.plan.actions[0].values[0][0]
        if (type(self.after[0]) is bool) != (type(expected) is bool) or self.after[0] != expected:
            raise NativeSessionError("SESSION_READBACK_FAILED")
        if self.after[2]:
            raise NativeSessionError("SESSION_FORMULA_UNEXPECTED")
        self.state = "verified"
        return self.inspect()

    def inspect(self) -> dict[str, Any]:
        current = self._read()
        if self.state == "verified" and not _matches(current,self.after):
            raise NativeSessionError("SESSION_RESULT_CHANGED")
        return {"state": self.state, "value": current[0], "formula": current[1],
                "writeCalls": self.write_calls, "restoreCalls": self.restore_calls,
                "persistence": "session"}

    def _verify_copy(self):
        self.verify()
        if self.before_copy is None or self.copy_sheet is None:raise NativeSessionError('SESSION_COPY_MISSING')
        books=self.application.Workbooks
        if sum(self.same(books.Item(i),self.before_copy) for i in range(1,int(books.Count)+1))!=1:
            raise NativeSessionError('SESSION_COPY_OR_WINDOWS_CHANGED')
        if bool(self.before_copy.Saved) or int(self.before_copy.Worksheets.Count)!=1 or not self.same(self.copy_sheet.Parent,self.before_copy):
            raise NativeSessionError('SESSION_COPY_CHANGED')
        if not self.same(self.before_copy.Worksheets.Item(1),self.copy_sheet) or not self.same(self.copy_cell.Parent,self.copy_sheet):
            raise NativeSessionError('SESSION_COPY_CHANGED')
        if not _matches((_scalar(self.copy_cell.Value2),_scalar(self.copy_cell.Formula),self.copy_cell.HasFormula),self.before):
            raise NativeSessionError('SESSION_COPY_CHANGED')

    def _verify_panel_windows(self):
        self._verify_copy()
        for book, sheet, held in ((self.workbook,self.sheet,self.original_window),
                                  (self.before_copy,self.copy_sheet,self.copy_window)):
            windows=book.Windows
            if int(windows.Count)!=1 or not self.same(windows.Item(1),held):
                raise NativeSessionError('SESSION_COPY_OR_WINDOWS_CHANGED')
            if (not self.same(held.Application,self.application) or not self.same(held.ActiveSheet,sheet)
                or not self.same(held.ActiveSheet.Parent,book)):
                raise NativeSessionError('SESSION_COPY_OR_WINDOWS_CHANGED')

    def _verify_panel_viewport(self, *, require_target=True):
        self._verify_panel_windows()
        for window, sheet, cell in ((self.original_window,self.sheet,self.cell),
                                    (self.copy_window,self.copy_sheet,self.copy_cell)):
            visible=window.VisibleRange
            if not self.same(visible.Parent,sheet) or int(visible.Areas.Count)!=1:
                raise NativeSessionError('SESSION_COMPARISON_VIEWPORT_UNVERIFIED')
            row,col=int(cell.Row),int(cell.Column)
            if require_target and not (int(visible.Row)<=row<int(visible.Row)+int(visible.Rows.Count)
                    and int(visible.Column)<=col<int(visible.Column)+int(visible.Columns.Count)):
                raise NativeSessionError('SESSION_COMPARISON_TARGET_NOT_VISIBLE')

    def read_panel_comparison(self):
        # Describe/retain ownership before arranging; a layout failure must not
        # lose the controller's reference to this real execution-before copy.
        self._verify_panel_windows()
        if self.state!='verified':raise NativeSessionError('SESSION_RESULT_NOT_REVIEWABLE')
        self.inspect()
        return {'state':'ready' if self.panel_comparing else 'suspended',
                'copyName':str(self.before_copy.Name),'copySheet':str(self.copy_sheet.Name),
                'copyRetained':True,'genuineBeforeCopy':True}

    def show_panel_comparison(self):
        self.read_panel_comparison()
        if not self.panel_comparing:
            self.copy_window.Visible=True
            self.original_window.Activate()
            if self.application.Windows.CompareSideBySideWith(str(self.copy_window.Caption)) is not True:
                raise NativeSessionError('SESSION_SIDE_BY_SIDE_UNAVAILABLE')
            self.panel_comparing=True  # ownership survives later viewport/sync errors
            self.application.Windows.SyncScrollingSideBySide=True
            self.copy_window.Activate();self.copy_sheet.Activate();self.copy_cell.Select()
            self.original_window.Activate();self.sheet.Activate();self.cell.Select()
        if self.application.Windows.SyncScrollingSideBySide is not True:
            raise NativeSessionError('SESSION_COMPARISON_SYNC_UNVERIFIED')
        self._verify_panel_viewport()
        return self.read_panel_comparison()

    def hide_panel_comparison(self):
        self.read_panel_comparison()
        if self.panel_comparing:
            if self.application.Windows.BreakSideBySide() is False:
                raise NativeSessionError('SESSION_COMPARISON_NOT_CLOSED')
        self.copy_window.Visible=False
        if self.copy_window.Visible is not False:
            raise NativeSessionError('SESSION_COPY_NOT_SUSPENDED')
        self.original_window.Activate()
        self.panel_comparing=False
        return {'state':'suspended','copyRetained':True}

    def component_info(self):
        self.verify()
        return self._component_ready()

    def _component_ready(self):
        from .wps_instance_strip import WpsInstanceStrip
        if self.component is None:
            self.component=WpsInstanceStrip(self.application,NativeSessionError)
        component=self.component
        if component is None or int(component.ProtocolVersion)!=1 or component.FactoryReady is not True:
            raise NativeSessionError('SESSION_STRIP_NOT_READY')
        return {'state':'component_ready','componentVersion':str(component.ImplementationVersion)}

    def show_comparison(self):
        self._verify_copy()
        if self.state!='verified':raise NativeSessionError('SESSION_RESULT_NOT_REVIEWABLE')
        self.inspect()
        if self.component is not None and self.comparison_nonce:
            if str(self.component.ReadState(self.comparison_nonce))=='ready':
                return {'state':'ready','componentVersion':str(self.component.ImplementationVersion),
                        'copyName':str(self.before_copy.Name),'copySheet':str(self.copy_sheet.Name),
                        'copyRetained':True,'genuineBeforeCopy':True}
        self.component_info()
        component=self.component
        self.copy_window.Visible=True
        self.original_window.Activate()
        if not self.application.Windows.CompareSideBySideWith(str(self.copy_window.Caption)):
            raise NativeSessionError('SESSION_SIDE_BY_SIDE_UNAVAILABLE')
        self.application.Windows.SyncScrollingSideBySide=True
        self.copy_window.Activate();self.copy_cell.Select()
        self.original_window.Activate();self.cell.Select()
        nonce=str(uuid.uuid4())
        state=component.OpenComparison(self.copy_window,self.original_window,nonce,
                    capability_int('nativeReviewStrip','heightPoints'),capability_int('nativeReviewStrip','leaseSeconds'))
        if state!='ready':raise NativeSessionError('SESSION_STRIP_NOT_READY')
        self.comparison_nonce=nonce
        self._verify_panel_viewport()
        return {'state':'ready','componentVersion':str(component.ImplementationVersion),
                'copyName':str(self.before_copy.Name),'copySheet':str(self.copy_sheet.Name),
                'copyRetained':True,'genuineBeforeCopy':True}

    def read_comparison(self):
        self._verify_copy()
        self.inspect()
        if self.component is None or self.comparison_nonce is None:raise NativeSessionError('SESSION_COMPARISON_NOT_OPEN')
        # Opening positions the changed cell; polling permits user scrolling
        # within these same held/authorized sheets. Offscreen is not disconnect.
        self._verify_panel_viewport(require_target=False)
        return {'state':str(self.component.ReadState(self.comparison_nonce)),
                'componentVersion':str(self.component.ImplementationVersion)}

    def hide_comparison(self):
        self._verify_copy()
        if not self.comparison_nonce:return {'state':'suspended','copyRetained':True}
        if self.component is not None and self.comparison_nonce:
            self.component.CloseComparison(self.comparison_nonce)
        if self.application.Windows.BreakSideBySide() is False:raise NativeSessionError('SESSION_COMPARISON_NOT_CLOSED')
        self.copy_window.Visible=False
        self.original_window.Activate()
        self.comparison_nonce=None
        return {'state':'suspended','copyRetained':True}

    def discard(self) -> dict[str, Any]:
        self.verify()
        if self.state == "restored":
            return self.inspect()
        if self.state != "verified" or self.before is None or not _matches(self._read(),self.after):
            raise NativeSessionError("SESSION_UNDO_CONFLICT")
        self.verify()
        self.state = "undoing"
        self.restore_calls += 1
        old_value, old_formula, had_formula = self.before
        if had_formula:
            self.cell.Formula = old_formula
        elif old_value is None:
            self.cell.ClearContents()
        else:
            self.cell.Value2 = old_value
        if not _matches(self._read(),self.before):
            raise NativeSessionError("SESSION_RESTORE_FAILED")
        self.state = "restored"
        return self.inspect()


class StaSessionWorker:
    """Queue only fixed operations; no callable or code supplied by the client."""
    def __init__(self, binder: Callable[..., BoundLiteralSession], recovery_card_factory=None):
        self.alive = threading.Event(); self.alive.set()
        self.page = threading.Event(); self.page.set()
        self._initial_commit = False
        self.recovery_card_factory = recovery_card_factory
        self.execution_id = None
        self.review_key = None
        self._scope = None
        self._prepared_review = None
        self._review_claimed = False
        self._review_deadline = None
        self.recovery_status = None
        self.commands: queue.Queue = queue.Queue()
        self.lock=threading.Lock()
        self.binder = binder
        self.diagnostic_id = str(uuid.uuid4())
        self.thread = threading.Thread(target=self._run, daemon=True, name="wps-session-sta")
        self.thread.start()

    def submit(self, operation: str, payload: Any = None) -> Future:
        future: Future = Future()
        with self.lock:
            if not self.alive.is_set() or not self.page.is_set():
                future.set_exception(NativeSessionError("SESSION_EXPIRED"))
            else:
                self.commands.put((operation, payload, future))
        return future

    def revoke(self) -> None:
        with self.lock:
            self.page.clear()
            self.alive.clear()  # visible to the owner BEFORE the next cell operation
            self.commands.put(None)

    def disconnect(self) -> bool:
        with self.lock:
            self.page.clear()  # held host objects stay alive; the old page's write right stops immediately.
            if self.recovery_card_factory is not None and self.execution_id is not None and self._initial_commit:
                return True
            self.alive.clear()
            self.commands.put(None)
            return False

    def submit_review(self, operation, payload):
        future = Future()
        with self.lock:
            if not self.alive.is_set() or self.page.is_set():
                future.set_exception(NativeSessionError('SESSION_EXPIRED'))
            else:
                self.commands.put((f'review:{operation}', payload, future))
        return future

    def owns_recovery(self):
        with self.lock:
            return self.recovery_card_factory is not None and self.alive.is_set() and (
                self._initial_commit or not self.page.is_set())

    def close_review(self):
        if self.recovery_status and self.recovery_status['state'] in ('pending', 'reviewing'):
            self.recovery_status = {**self.recovery_status, 'state': 'unavailable'}
        self.revoke()

    @staticmethod
    def _verify_recovery_document(session):
        session.verify()
        if not session.same(session.application.ActiveWorkbook, session.workbook):
            raise NativeSessionError('SESSION_RECOVERY_ACTIVE_BOOK_CHANGED')
        if session.original_window is None or not session.same(session.application.ActiveWindow, session.original_window):
            raise NativeSessionError('SESSION_RECOVERY_ACTIVE_WINDOW_CHANGED')

    def _show_recovery(self, session):
        from .wps_multisheet_session import MultiSheetLiteralSession
        if (not isinstance(session, MultiSheetLiteralSession) or len(session.targets) < 2 or session.write_in_flight
                or not 0 < session.verified_actions < len(session.targets) or session.state != 'frozen'):
            raise NativeSessionError('SESSION_RECOVERY_CHECKPOINT_UNAVAILABLE')
        self._verify_recovery_document(session)
        session._verify_write_boundary()
        card = self.recovery_card_factory(session, NativeSessionError)
        card.open(session)
        return card

    def _poll_recovery(self, session, card):
        self._verify_recovery_document(session)
        if time.monotonic() > card.expires:
            raise NativeSessionError('SESSION_RECOVERY_CARD_EXPIRED')
        if card.poll() and session.state == 'frozen':
            generation = session._claim_frozen_write(session.plan.id, 0, session.verified_actions)
            receipt = session._commit_owned_write(generation, self.alive)
            self._review_deadline = time.monotonic() + capability_int('wpsNativeSession','recoveryReviewSeconds')
            self.recovery_status = self._recovery_summary(session, 'pending')
            logger.info('wps_native_recovery session=%s outcome=continued writes=%s', self.diagnostic_id, receipt['writeCalls'])
            return False
        return True

    def _review_operation(self, session, operation, data):
        if self._review_deadline is None or time.monotonic() >= self._review_deadline or not self.alive.is_set():
            raise NativeSessionError('SESSION_EXPIRED')
        if operation == 'attachReview':
            self._verify_recovery_document(session)
            if (self._review_claimed or self.review_key is None or data.recovery.executionId != self.execution_id
                    or not secrets.compare_digest(self.review_key, data.reviewKey)
                    or data.recovery.workbookPathHash != session.native_binding.get('workbookPathHash')
                    or data.scope != self._scope):
                raise NativeSessionError('SESSION_RECOVERY_REVIEW_UNAUTHORIZED')
            session._verify_write_boundary()
            result = session.inspect()
            result['recoveredPlan'] = session.plan.model_dump(mode='json', exclude_none=True)
            result['recoveredBefore'] = self._prepared_review
            self.review_key = None
            self._review_claimed = True
            self.recovery_status = self._recovery_summary(session, 'reviewing')
            return result
        if not self._review_claimed:
            raise NativeSessionError('SESSION_RECOVERY_REVIEW_UNAUTHORIZED')
        session.verify()
        if operation == 'inspect': return session.inspect()
        if operation == 'discard': return session._discard_owned_write(session._write_generation)
        if operation == 'mark': return session.mark_review()
        if operation == 'clearMarks': return session.clear_review_marks()
        if operation == 'readPanelComparison': return session.read_panel_comparison()
        if operation == 'showPanelComparison': return session.show_panel_comparison()
        if operation == 'hidePanelComparison': return session.hide_panel_comparison()
        if operation == 'configureComparison': return session.configure_comparison()
        if operation == 'showComparison': return session.show_comparison(data.sheet)
        if operation == 'readComparison': return session.read_comparison()
        if operation == 'hideComparison': return session.hide_comparison()
        if operation == 'finishRecoveryReview':
            restored = data.reviewDecision == 'discarded'
            if session.state != ('restored' if restored else 'verified'):
                raise NativeSessionError('SESSION_RECOVERY_REVIEW_UNVERIFIED')
            session.inspect()
            session.clear_review_marks()
            self.recovery_status = self._recovery_summary(session, data.reviewDecision)
            self._review_deadline = None
            self.revoke()
            return self.recovery_status
        raise NativeSessionError('SESSION_OPERATION_UNSUPPORTED')

    def _recovery_summary(self, session, state):
        return dict(executionId=self.execution_id, planId=session.plan.id, state=state,
                    writeCalls=session.write_calls, restoreCalls=session.restore_calls, writeProgress=session._write_progress())

    def _run(self) -> None:
        import pythoncom
        pythoncom.CoInitialize()
        session = None
        card = None
        next_poll = 0.0
        try:
            while self.alive.is_set():
                if not self.page.is_set() and self.recovery_card_factory is not None:
                    if time.monotonic() >= next_poll:
                        try:
                            if self._review_deadline is not None:
                                if time.monotonic() >= self._review_deadline:
                                    raise NativeSessionError('SESSION_RECOVERY_REVIEW_EXPIRED')
                                session.verify()
                                if not self._review_claimed:
                                    self._verify_recovery_document(session)
                            elif card is None:
                                card = self._show_recovery(session)
                                self.recovery_status = self._recovery_summary(session, 'waiting_native')
                                logger.info('wps_native_recovery session=%s outcome=waiting_native verified=%s',
                                            self.diagnostic_id, session.verified_actions)
                            elif not self._poll_recovery(session, card):
                                card.close()
                                card = None
                        except Exception as exc:
                            code = exc.code if isinstance(exc, NativeSessionError) else 'SESSION_NATIVE_UNAVAILABLE'
                            logger.info('wps_native_recovery session=%s stopped=%s', self.diagnostic_id, code)
                            if self.recovery_status:
                                self.recovery_status = {**self.recovery_status, 'state': 'unavailable'}
                            break
                        next_poll = time.monotonic() + .25
                try: item = self.commands.get(timeout=.05)
                except queue.Empty:
                    pythoncom.PumpWaitingMessages(); continue
                if item is None: break
                op, data, future = item
                started=time.perf_counter()
                try:
                    if op.startswith('review:'):
                        result = self._review_operation(session, op.removeprefix('review:'), data)
                    elif not self.alive.is_set() or not self.page.is_set():
                        raise NativeSessionError("SESSION_EXPIRED")
                    elif op == "authorize":
                        if session is not None: raise NativeSessionError("SESSION_ALREADY_AUTHORIZED")
                        session = self.binder(data, self.alive)
                        self._scope = data
                        session.diagnostic_id = self.diagnostic_id
                        logger.info('wps_native_binding session=%s binding=%s',self.diagnostic_id,
                                    json.dumps(session.native_binding,sort_keys=True))
                        result = {"state": "authorized", "persistence": "session"}
                    elif session is None: raise NativeSessionError("SESSION_NOT_AUTHORIZED")
                    elif op == "prepare":
                        result = session.prepare(data.plan, data.trustedLiteral)
                        if self.recovery_card_factory is not None and len(getattr(session, 'targets', ())) > 1:
                            self.execution_id = str(uuid.uuid4())
                            self.review_key = secrets.token_hex(24)
                            self._prepared_review = dict(result)
                            result['executionId'] = self.execution_id
                            result['reviewKey'] = self.review_key
                    elif op == 'commit' and self.execution_id is not None:
                        with self.lock:
                            if not self.page.is_set() or not self.alive.is_set():
                                raise NativeSessionError('SESSION_EXPIRED')
                            self._initial_commit = True
                        try:
                            result = session._commit_owned_write(0, self.page)
                        finally:
                            with self.lock:
                                self._initial_commit = False
                    elif op in ("commit", "inspect", "discard"): result = getattr(session, op)()
                    elif op=='mark':result=session.mark_review()
                    elif op=='clearMarks':result=session.clear_review_marks()
                    elif op=='componentInfo':result=session.component_info()
                    elif op=='showPanelComparison':result=session.show_panel_comparison()
                    elif op=='readPanelComparison':result=session.read_panel_comparison()
                    elif op=='hidePanelComparison':result=session.hide_panel_comparison()
                    elif op=='configureComparison':result=session.configure_comparison()
                    elif op=='showComparison' and data.sheet is not None:
                        result=session.show_comparison(data.sheet)
                    elif op in ("showComparison","readComparison","hideComparison"):
                        result=getattr(session,{'showComparison':'show_comparison','readComparison':'read_comparison','hideComparison':'hide_comparison'}[op])()
                    else: raise NativeSessionError("SESSION_OPERATION_UNSUPPORTED")
                    logger.info('wps_native_session operation=%s state=%s writes=%s restores=%s component=%s durationMs=%.1f session=%s',op,
                                result.get('state'),result.get('writeCalls'),result.get('restoreCalls'),result.get('componentVersion'),
                                (time.perf_counter()-started)*1000,self.diagnostic_id)
                    if not future.done(): future.set_result(result)
                except BaseException as exc:
                    # Never carry a COM exception/traceback (and retained COM
                    # locals) into the ASGI thread or response/log.
                    code=exc.code if isinstance(exc,NativeSessionError) else 'SESSION_NATIVE_UNAVAILABLE'
                    logger.info('wps_native_session operation=%s rejected=%s session=%s',op,code,self.diagnostic_id)
                    if not future.done(): future.set_exception(NativeSessionError(code))
                pythoncom.PumpWaitingMessages()
        finally:
            if card is not None:
                try:
                    card.close()
                except Exception:
                    logger.info('wps_native_recovery session=%s component_close_failed=true', self.diagnostic_id)
            self.alive.clear()
            self.review_key = self._prepared_review = self._scope = None
            while not self.commands.empty():
                item=self.commands.get_nowait()
                if item is not None and not item[2].done(): item[2].set_exception(NativeSessionError("SESSION_EXPIRED"))
            session = None  # release retained references on their owner STA
            pythoncom.CoUninitialize()


def bind_native_scope(scope: Any, alive: threading.Event) -> BoundLiteralSession:
    import win32gui as gui
    import win32process
    import pythoncom
    import ntpath
    from .excel_window_layout import WindowsExcelWindows, path_hash
    native=WindowsExcelWindows()
    candidates=[]
    def scan(root, _):
        children=[]
        if gui.GetClassName(root)=="EXCEL7": children.append(root)
        gui.EnumChildWindows(root, lambda h,_: children.append(h) if gui.GetClassName(h)=="EXCEL7" else None, None)
        for child in children:
            try:
                pid=win32process.GetWindowThreadProcessId(child)[1]
                proc=native.api.OpenProcess(0x410, False, pid)
                try: image=native.process.GetModuleFileNameEx(proc,0)
                finally: proc.Close()
                if ntpath.basename(image).lower()!="et.exe": continue
                def get(window):
                    book=window.ActiveSheet.Parent
                    if path_hash(str(book.FullName))==scope.workbookPathHash:
                        return window.Application,book
                result=native._document_window(child,get,raise_errors=True)
                if result is not None: candidates.append(result)
            except Exception: continue
    gui.EnumWindows(scan,None)
    def same(a,b):
        return a._oleobj_.QueryInterface(pythoncom.IID_IUnknown)==b._oleobj_.QueryInterface(pythoncom.IID_IUnknown)
    unique=[]
    for app,book in candidates:
        if not any(same(book,old[1]) for old in unique): unique.append((app,book))
    if len(unique)!=1: raise NativeSessionError("SESSION_BOOK_AMBIGUOUS")
    app,book=unique[0]
    version=str(app.Version).strip()
    prefixes=capabilities()['wpsWrite']['verifiedVersionPrefixes']+capabilities()['wpsWrite']['developmentVersionPrefixes']
    if not any(version==p or version.startswith(p+'.') for p in prefixes):
        raise NativeSessionError('SESSION_HOST_VERSION_BLOCKED')
    sheets={}
    for selected in scope.sheets:
        if selected.name in sheets or selected.index>int(book.Worksheets.Count): raise NativeSessionError("SESSION_SCOPE")
        sheet=book.Worksheets.Item(selected.index)
        if str(sheet.Name)!=selected.name: raise NativeSessionError("SESSION_SCOPE_CHANGED")
        sheets[selected.name]=sheet
    from .wps_multisheet_session import MultiSheetLiteralSession
    session=MultiSheetLiteralSession(app,book,sheets,same,alive)
    session.verify()
    session.native_binding={'workbookPathHash':scope.workbookPathHash}
    # Diagnostic only. Failure to observe a HWND must not create or weaken authorization.
    try:
        window=book.Windows.Item(1)
        hwnd=int(window.Hwnd)
        session.native_binding.update(nativeWindow=hwnd,
            nativePid=win32process.GetWindowThreadProcessId(hwnd)[1], rootWindow=gui.GetAncestor(hwnd,2))
    except Exception:
        session.native_binding['windowObservation']='unobserved'
    return session
