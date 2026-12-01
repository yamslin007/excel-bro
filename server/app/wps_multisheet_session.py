"""One volatile transaction, one before workbook, retained per-sheet targets.

The native UI can request a target ordinal, never a worksheet handle or script.
All business setters and view changes use the original STA-held objects.
"""
from __future__ import annotations
from dataclasses import dataclass
import hashlib,json,re,uuid,time,logging
import threading
from .wps_native_session import BoundLiteralSession,NativeSessionError,_scalar,_matches,_fingerprint
from .capabilities import capabilities,capability_int
from .models import WpsNativeWriteProgress
logger=logging.getLogger(__name__)

@dataclass
class Target:
    name:str
    address:str
    sheet:object
    cell:object
    expected:object
    before:tuple|None=None
    after:tuple|None=None
    copy_sheet:object=None
    copy_cell:object=None

class MultiSheetLiteralSession(BoundLiteralSession):
    def __init__(self,*args,**kwargs):
        super().__init__(*args,**kwargs)
        self.targets:list[Target]=[]
        self.verified_actions = 0
        self.write_in_flight = False
        self._write_generation = 0
        self.selected=0
        self.navigation_configured=False

    def verify(self):
        super().verify()
        for target in self.targets:
            if not self.same(target.cell.Parent,target.sheet) or str(target.sheet.Name)!=target.name:
                self.invalid=True
                raise NativeSessionError('SESSION_RANGE_REPLACED')

    def _read_target(self,target):
        self.verify()
        has_formula=target.cell.HasFormula
        if type(has_formula) is not bool:raise NativeSessionError('SESSION_FORMULA_KIND_UNKNOWN')
        value=(_scalar(target.cell.Value2),_scalar(target.cell.Formula),has_formula)
        self.verify()
        return value

    def _current(self,index):
        target=self.targets[index]
        self.sheet,self.cell,self.before,self.after=target.sheet,target.cell,target.before,target.after
        self.copy_sheet,self.copy_cell=target.copy_sheet,target.copy_cell
        self.selected=index

    def _receipt(self,include_current=False):
        # Read-only batch: all retained identities before and after the batch.
        # Never used by setters; their per-target before/after checks stay intact.
        if include_current:self.verify()
        result=self._result_rows(include_current)
        if include_current:self.verify()
        return result

    def _write_progress(self):
        if not self.targets:
            return super()._write_progress()
        return WpsNativeWriteProgress(
            totalActions=len(self.targets),
            verifiedActions=self.verified_actions,
            inFlightActionIndex=self.verified_actions if self.write_in_flight else None,
        ).model_dump()

    def _result_rows(self,include_current):
        # Private read-only batch body. Callers bracket it with live identity
        # proofs; business setters never use this path.
        result=[]
        for target in self.targets:
            row={'sheet':target.name,'range':target.address,'beforeValue':target.before[0],
                 'beforeFormula':target.before[1],'snapshotFingerprint':_fingerprint(*target.before)}
            if include_current:
                has_formula=target.cell.HasFormula
                if type(has_formula) is not bool:raise NativeSessionError('SESSION_FORMULA_KIND_UNKNOWN')
                current=(_scalar(target.cell.Value2),_scalar(target.cell.Formula),has_formula)
                expected=target.after if self.state=='verified' else target.before if self.state=='restored' else None
                if expected is not None and not _matches(current,expected):
                    raise NativeSessionError('SESSION_RESULT_CHANGED')
                row.update(value=current[0],formula=current[1])
            result.append(row)
        return result

    def prepare(self,plan,trusted_literal):
        if len(plan.actions)==1:return super().prepare(plan,trusted_literal)
        self.verify()
        if self.state!='authorized':raise NativeSessionError('SESSION_ALREADY_PREPARED')
        caps=capabilities()
        if not caps['wpsWrite']['enabled'] or 'writeValues' not in caps['wpsWrite']['allowedActions'] or 'writeValues' not in caps['wpsNativeSession']['allowedActions']:
            raise NativeSessionError('SESSION_CAPABILITY_DISABLED')
        if not trusted_literal or plan.localResultRef:raise NativeSessionError('SESSION_LITERAL_ONLY')
        limit=min(capability_int('wpsNativeSession','maxCells'),capability_int('wpsNativeSession','maxTargetSheets'))
        if not 1<len(plan.actions)<=limit:raise NativeSessionError('SESSION_TARGET_LIMIT')
        specs=[];names=set()
        for action in plan.actions:
            if action.type!='writeValues' or action.sheet not in self.sheets:raise NativeSessionError('SESSION_SCOPE')
            if action.sheet in names:raise NativeSessionError('SESSION_ONE_CELL_PER_SHEET')
            if len(action.sheet.encode('utf-16-le'))>62:raise NativeSessionError('SESSION_SHEET_LABEL_TOO_LONG')
            names.add(action.sheet)
            match=re.fullmatch(r'\$?([A-Za-z]{1,3})\$?([1-9][0-9]{0,6})(?::\$?\1\$?\2)?',action.range)
            if not match or len(action.values)!=1 or len(action.values[0])!=1:raise NativeSessionError('SESSION_SINGLE_CELL_ONLY')
            column=0
            for char in match[1].upper():column=column*26+ord(char)-64
            if column>16384 or int(match[2])>1048576:raise NativeSessionError('SESSION_CELL_BOUNDS')
            expected=_scalar(action.values[0][0])
            if isinstance(expected,str) and expected.startswith(('=','+','-','@')):raise NativeSessionError('SESSION_LITERAL_FORMULA_AMBIGUOUS')
            specs.append((action,expected))
        self.state='preparing'
        for action,expected in specs:
            sheet=self.sheets[action.sheet]
            # Bind exactly once from an authorized retained sheet, never rebind.
            target=Target(action.sheet,action.range,sheet,sheet.Range(action.range),expected)
            self.targets.append(target);self.verify()
            if self.workbook.ReadOnly is not False or sheet.ProtectContents is not False or target.cell.MergeCells is not False:
                raise NativeSessionError('SESSION_NOT_WRITABLE')
            target.before=self._read_target(target)
            if not target.before[2] and isinstance(target.before[0],str) and target.before[0].startswith(('=','+','-','@')):
                raise NativeSessionError('SESSION_RESTORE_TEXT_AMBIGUOUS')
        self._capture_book_context()
        previous=None
        for index,target in enumerate(self.targets):
            self.verify()
            if previous is None:
                target.sheet.Copy()
                self.before_copy=self.application.ActiveWorkbook
                if self.same(self.before_copy,self.workbook) or any(self.same(self.before_copy,book) for book,_ in self.parked_books):
                    raise NativeSessionError('SESSION_BEFORE_COPY_UNVERIFIED')
                self.verify()
            else:
                target.sheet.Copy(None,previous)
            copy=self.before_copy
            if not self.same(self.application.ActiveWorkbook,copy) or bool(copy.Saved) or int(copy.Worksheets.Count)!=index+1:
                raise NativeSessionError('SESSION_BEFORE_COPY_UNVERIFIED')
            held=[t.copy_sheet for t in self.targets[:index]]
            created=[copy.Worksheets.Item(i) for i in range(1,index+2)
                     if not any(self.same(copy.Worksheets.Item(i),old) for old in held)]
            if len(created)!=1:raise NativeSessionError('SESSION_BEFORE_COPY_UNVERIFIED')
            target.copy_sheet=created[0]
            target.copy_cell=target.copy_sheet.Range(target.address)
            current=(_scalar(target.copy_cell.Value2),_scalar(target.copy_cell.Formula),target.copy_cell.HasFormula)
            if not _matches(current,target.before):raise NativeSessionError('SESSION_BEFORE_COPY_CHANGED')
            previous=target.copy_sheet
        self.copy_window=self.before_copy.Windows.Item(1)
        self._current(0)
        self.copy_window.Activate();self.copy_sheet.Activate();self.copy_cell.Select()
        self.original_window.Activate();self.sheet.Activate();self.cell.Select()
        self.copy_window.Visible=False
        for target in self.targets:
            if not _matches(self._read_target(target),target.before):raise NativeSessionError('SESSION_BEFORE_CHANGED')
        self.plan=plan.model_copy(deep=True);self._current(0);self.state='prepared'
        rows=self._receipt()
        aggregate=hashlib.sha256(json.dumps(rows,sort_keys=True,ensure_ascii=False).encode()).hexdigest()
        return {'state':'prepared','beforeValue':self.before[0],'beforeFormula':self.before[1],
                'snapshotFingerprint':aggregate,'writeCalls':0,'targets':rows,'writeProgress':self._write_progress()}

    def commit(self):
        if not self.targets:
            return super().commit()
        # The WebSocket owns only the initial generation, and its connection
        # event also expires the native session. It cannot claim a frozen write.
        return self._commit_owned_write(0, self.alive)

    def _check_write_generation(self, generation: int) -> None:
        if threading.get_ident() != self.thread:
            raise NativeSessionError('SESSION_WRONG_THREAD')
        if generation != self._write_generation:
            raise NativeSessionError('SESSION_WRITE_OWNER_CHANGED')

    def _stop_if_owner_left(self, owner_active: threading.Event) -> None:
        if owner_active.is_set():
            return
        if self.state in ('prepared', 'applying', 'resuming') and not self.write_in_flight:
            self.state = 'frozen'
        raise NativeSessionError('SESSION_EXPIRED')

    def _verify_write_boundary(self) -> None:
        if not self.targets:
            return super()._verify_write_boundary()
        self._verify_copy()
        for index, target in enumerate(self.targets):
            if index < self.verified_actions:
                if target.after is None or not _matches(self._read_target(target), target.after):
                    raise NativeSessionError('SESSION_RESULT_CHANGED')
                continue
            if not _matches(self._read_target(target), target.before):
                raise NativeSessionError('SESSION_BEFORE_CHANGED')
            if self.workbook.ReadOnly is not False or target.sheet.ProtectContents is not False or target.cell.MergeCells is not False:
                raise NativeSessionError('SESSION_NOT_WRITABLE')

    def _claim_frozen_write(self, plan_id: str, generation: int, verified_actions: int) -> int:
        """Internal STA transition, reserved for a separately verified host caller."""
        self._check_write_generation(generation)
        self.verify()
        if (self.state != 'frozen' or self.write_in_flight or self.plan is None
                or plan_id != self.plan.id or verified_actions != self.verified_actions):
            raise NativeSessionError('SESSION_WRITE_CHECKPOINT_CHANGED')
        self._verify_write_boundary()
        self._write_generation += 1
        self.state = 'resuming'
        return self._write_generation

    def _commit_owned_write(self, generation: int, owner_active: threading.Event):
        self._check_write_generation(generation)
        self._stop_if_owner_left(owner_active)
        self.verify()
        if self.state == 'verified':
            return self.inspect()
        if self.state not in ('prepared', 'resuming'):
            raise NativeSessionError('SESSION_NOT_PREPARED')
        self._verify_write_boundary()
        self.state='applying'
        while self.verified_actions < len(self.targets):
            self._stop_if_owner_left(owner_active)
            target = self.targets[self.verified_actions]
            self.verify()
            if not _matches(self._read_target(target),target.before):raise NativeSessionError('SESSION_BEFORE_CHANGED')
            if self.workbook.ReadOnly is not False or target.sheet.ProtectContents is not False or target.cell.MergeCells is not False:
                raise NativeSessionError('SESSION_NOT_WRITABLE')
            self.verify()
            self._stop_if_owner_left(owner_active)
            self.write_in_flight = True
            self.write_calls += 1
            target.cell.Value2=target.expected
            after = self._read_target(target)
            if after[2] or after[0]!=target.expected or (type(after[0]) is bool)!=(type(target.expected) is bool):
                raise NativeSessionError('SESSION_READBACK_FAILED')
            target.after = after
            self.verified_actions += 1
            self.write_in_flight = False
        self._stop_if_owner_left(owner_active)
        self.state='verified';self._current(self.selected)
        return self.inspect()

    def inspect(self):
        if not self.targets:return super().inspect()
        rows=self._receipt(include_current=True)
        first=rows[0]
        return {'state':self.state,'value':first['value'],'formula':first['formula'],
                'writeCalls':self.write_calls,'restoreCalls':self.restore_calls,'persistence':'session','targets':rows,
                'writeProgress':self._write_progress()}

    def discard(self):
        if not self.targets:return super().discard()
        return self._discard_owned_write(0)

    def _discard_owned_write(self, generation: int):
        self._check_write_generation(generation)
        self.verify()
        if self.state=='restored':return self.inspect()
        if self.state!='verified':raise NativeSessionError('SESSION_UNDO_CONFLICT')
        # Preflight all cells before any restore; a conflict cannot restore a prefix.
        for target in self.targets:
            if not _matches(self._read_target(target),target.after):raise NativeSessionError('SESSION_UNDO_CONFLICT')
        self.state='undoing'
        for target in self.targets:
            self.verify()
            if not _matches(self._read_target(target),target.after):raise NativeSessionError('SESSION_UNDO_CONFLICT')
            self.verify();self.restore_calls+=1
            value,formula,had_formula=target.before
            if had_formula:target.cell.Formula=formula
            elif value is None:target.cell.ClearContents()
            else:target.cell.Value2=value
            if not _matches(self._read_target(target),target.before):raise NativeSessionError('SESSION_RESTORE_FAILED')
        self.state='restored'
        return self.inspect()

    def _verify_copy(self):
        if not self.targets:return super()._verify_copy()
        self.verify();self._copy_snapshot()

    def _copy_snapshot(self):
        copy=self.before_copy
        # ET collection dispatch acquisition is expensive. Keep these wrappers
        # only for this read batch, still reading live Count/Item membership.
        books=self.application.Workbooks
        if copy is None:raise NativeSessionError('SESSION_COPY_MISSING')
        if sum(self.same(books.Item(i),copy) for i in range(1,int(books.Count)+1))!=1 or bool(copy.Saved):
            raise NativeSessionError('SESSION_COPY_CHANGED')
        sheets=copy.Worksheets
        if int(sheets.Count)!=len(self.targets):raise NativeSessionError('SESSION_COPY_CHANGED')
        live=[sheets.Item(i) for i in range(1,len(self.targets)+1)]
        for target in self.targets:
            if (sum(self.same(sheet,target.copy_sheet) for sheet in live)!=1 or
                str(target.copy_sheet.Name)!=target.name or not self.same(target.copy_sheet.Parent,copy) or not self.same(target.copy_cell.Parent,target.copy_sheet)):
                raise NativeSessionError('SESSION_COPY_CHANGED')
            current=(_scalar(target.copy_cell.Value2),_scalar(target.copy_cell.Formula),target.copy_cell.HasFormula)
            if not _matches(current,target.before):raise NativeSessionError('SESSION_COPY_CHANGED')

    def _choose(self,name):
        matches=[i for i,target in enumerate(self.targets) if target.name==name]
        if len(matches)!=1:raise NativeSessionError('SESSION_COMPARISON_SHEET_SCOPE')
        return matches[0]

    def _select_pair(self,index):
        self._verify_copy()
        if not 0<=index<len(self.targets):raise NativeSessionError('SESSION_COMPARISON_SHEET_SCOPE')
        self._repaint_pair(index)
        # A paired view change is one presentation operation. Prove the complete
        # held pair/results after repaint, before changing any UI acknowledgement.
        self._comparison_proof(index,require_target=True)
        self._current(index)

    def _repaint_pair(self,index):
        # Presentation only, same strictly owned two-book ET. Restore even on
        # identity loss/COM failure; do not disable events or calculation.
        previous=getattr(self.application,'ScreenUpdating',None)
        started=time.perf_counter()
        try:
            if previous is True:
                self.application.ScreenUpdating=False
                if self.application.ScreenUpdating is not False:raise NativeSessionError('SESSION_COMPARISON_REPAINT_UNVERIFIED')
            self._position_pair(index)
        finally:
            if previous is True:
                self.application.ScreenUpdating=True
                if self.application.ScreenUpdating is not True:raise NativeSessionError('SESSION_COMPARISON_REPAINT_RESTORE_FAILED')
            logger.info('wps_comparison phase=paired_position durationMs=%.1f repaintBatch=%s',
                        (time.perf_counter()-started)*1000,previous is True)

    def _position_pair(self,index):
        target=self.targets[index]
        # Same two held windows. No Compare/Break call and no cell setter.
        for book,window in [(self.workbook,self.original_window),(self.before_copy,self.copy_window)]:
            windows=book.Windows
            if int(windows.Count)!=1 or not self.same(windows.Item(1),window) or not self.same(window.Application,self.application):
                raise NativeSessionError('SESSION_COPY_OR_WINDOWS_CHANGED')
        self.application.Windows.SyncScrollingSideBySide=False
        self.copy_window.Activate();target.copy_sheet.Activate();target.copy_cell.Select()
        self.original_window.Activate();target.sheet.Activate();target.cell.Select()
        row=max(1,int(target.cell.Row)-4);column=max(1,int(target.cell.Column)-3)
        for window,sheet in [(self.copy_window,target.copy_sheet),(self.original_window,target.sheet)]:
            window.ScrollRow=row;window.ScrollColumn=column
            if not self.same(window.ActiveSheet,sheet):raise NativeSessionError('SESSION_COMPARISON_SHEET_NOT_SELECTED')
            visible=window.VisibleRange
            if (not self.same(visible.Parent,sheet) or int(visible.Areas.Count)!=1 or
                not(int(visible.Row)<=int(target.cell.Row)<int(visible.Row)+int(visible.Rows.Count)) or
                not(int(visible.Column)<=int(target.cell.Column)<int(visible.Column)+int(visible.Columns.Count))):
                raise NativeSessionError('SESSION_COMPARISON_TARGET_NOT_VISIBLE')
            if int(window.ScrollRow)!=row or int(window.ScrollColumn)!=column:
                raise NativeSessionError('SESSION_COMPARISON_POSITION_UNVERIFIED')
        self.application.Windows.SyncScrollingSideBySide=True
        if self.application.Windows.SyncScrollingSideBySide is not True:raise NativeSessionError('SESSION_COMPARISON_SYNC_UNVERIFIED')

    def _comparison_proof(self,index,*,require_target):
        # One operation-local read-only proof, never cached across polls/calls.
        # This includes the same original/copy/result/window/viewport checks as
        # the nested helpers, without re-enumerating both books at every layer.
        self.verify()
        self._comparison_snapshot(index,require_target=require_target)
        self.verify()

    def _comparison_snapshot(self,index,*,require_target):
        # Private read-only body; callers own both bracketing identity proofs.
        self._result_rows(True)
        self._copy_snapshot()
        target=self.targets[index]
        for book,window,sheet,cell in ((self.workbook,self.original_window,target.sheet,target.cell),
                                      (self.before_copy,self.copy_window,target.copy_sheet,target.copy_cell)):
            windows=book.Windows
            if (int(windows.Count)!=1 or not self.same(windows.Item(1),window) or
                not self.same(window.Application,self.application) or not self.same(window.ActiveSheet,sheet) or
                not self.same(window.ActiveSheet.Parent,book)):
                raise NativeSessionError('SESSION_COPY_OR_WINDOWS_CHANGED')
            visible=window.VisibleRange
            if not self.same(visible.Parent,sheet) or int(visible.Areas.Count)!=1:
                raise NativeSessionError('SESSION_COMPARISON_VIEWPORT_UNVERIFIED')
            if require_target and not (int(visible.Row)<=int(cell.Row)<int(visible.Row)+int(visible.Rows.Count) and
                                      int(visible.Column)<=int(cell.Column)<int(visible.Column)+int(visible.Columns.Count)):
                raise NativeSessionError('SESSION_COMPARISON_TARGET_NOT_VISIBLE')

    def _description(self,state='ready'):
        return {'state':state,'copyName':str(self.before_copy.Name),'copySheet':str(self.copy_sheet.Name),
                'copyRetained':True,'genuineBeforeCopy':True,
                'comparisonSheet':self.targets[self.selected].name if self.targets else self.plan.actions[0].sheet}

    def read_panel_comparison(self):
        result=super().read_panel_comparison()
        result['comparisonSheet']=self.targets[self.selected].name if self.targets else self.plan.actions[0].sheet
        return result

    def show_comparison(self,sheet_name=None):
        if not self.targets:
            if sheet_name is not None and sheet_name!=self.plan.actions[0].sheet:raise NativeSessionError('SESSION_COMPARISON_SHEET_SCOPE')
            result=super().show_comparison();result['comparisonSheet']=self.plan.actions[0].sheet;return result
        # One preflight of the held original/results/copy before UI changes.
        # No proof is cached across requests. The complete post-layout proof
        # below covers viewport changes made by the native strip as well.
        self._entry_phase('preflight',self._entry_preflight)
        if self.state!='verified':raise NativeSessionError('SESSION_RESULT_NOT_REVIEWABLE')
        index=self.selected if sheet_name is None else self._choose(sheet_name)
        if self.comparison_nonce and self.component.ReadState(self.comparison_nonce)=='ready':
            if index!=self.selected:
                self._select_pair(index)
                if self.navigation_configured:self.configure_comparison()
            else:
                # An acknowledgement/repeated open must not select or reset a
                # viewport already verified by the native navigation operation.
                self._verify_panel_viewport(require_target=False)
            return self._description()
        self._entry_phase('component',self._component_ready)
        self.copy_window.Visible=True;self.original_window.Activate()
        if self.application.Windows.CompareSideBySideWith(str(self.copy_window.Caption)) is not True:
            raise NativeSessionError('SESSION_SIDE_BY_SIDE_UNAVAILABLE')
        self._entry_phase('position',lambda:self._repaint_pair(index))
        nonce=str(uuid.uuid4())
        if self.component.OpenComparison(self.copy_window,self.original_window,nonce,
                capability_int('nativeReviewStrip','heightPoints'),capability_int('nativeReviewStrip','leaseSeconds'))!='ready':
            raise NativeSessionError('SESSION_STRIP_NOT_READY')
        self.comparison_nonce=nonce;self.navigation_configured=False
        self._entry_phase('final_proof',lambda:self._finish_entry(index))
        self._current(index)
        return self._description()

    def _entry_preflight(self):
        self.verify();self._result_rows(True);self._copy_snapshot()

    def _finish_entry(self,index):
        self._comparison_snapshot(index,require_target=True);self.verify()

    @staticmethod
    def _entry_phase(phase,operation):
        started=time.perf_counter()
        try:return operation()
        finally:logger.info('wps_comparison phase=entry_%s durationMs=%.1f',phase,(time.perf_counter()-started)*1000)

    def configure_comparison(self):
        if not self.comparison_nonce:raise NativeSessionError('SESSION_COMPARISON_NOT_OPEN')
        if not self.targets:
            self._verify_copy();self.inspect();self._verify_panel_viewport()
        else:self._comparison_proof(self.selected,require_target=True)
        return self._ack_comparison()

    def _ack_comparison(self):
        names=[target.name for target in self.targets] if self.targets else [self.plan.actions[0].sheet]
        self.component.ConfigureSheets(self.comparison_nonce,names,self.selected)
        self.navigation_configured=True
        return self._description()

    def read_comparison(self):
        if not self.targets:
            result=super().read_comparison();result['comparisonSheet']=self.plan.actions[0].sheet;return result
        # Read the UI signal promptly; each branch verifies live identity before
        # any view operation or response. ReadState cannot mutate sheet data.
        if not self.comparison_nonce:raise NativeSessionError('SESSION_COMPARISON_NOT_OPEN')
        state=self.component.ReadState(self.comparison_nonce)
        request=re.fullmatch(r'navigate:([0-9]+)',str(state))
        if request:
            index=int(request[1])
            if index>=len(self.targets):raise NativeSessionError('SESSION_COMPARISON_SHEET_SCOPE')
            self._select_pair(index)
            # The native drop-down/counter acknowledges only this verified pair.
            self._ack_comparison();state='ready'
        else:
            # Navigation already performed this complete proof in configure.
            # Idle polls still verify results, copy, both windows and viewport;
            # only duplicate scans within one operation are removed.
            self._comparison_proof(self.selected,require_target=False)
        return {'state':state,'componentVersion':str(self.component.ImplementationVersion),
                'comparisonSheet':self.targets[self.selected].name}
