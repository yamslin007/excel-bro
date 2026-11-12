import { newTaskId } from '@excel-bro/core/taskResume';

const PREFIX = 'excel-bro-readonly-selection-audit-v1:';
const PAGE = newTaskId();
const MAX_EVENTS = 160;
export type ReadonlyAuditKind = 'opened' | 'listeners-returned' | 'capture-started' | 'inputbox-called' |
  'inputbox-returned' | 'getter-attempt' | 'getter-returned' | 'capture-completed' |
  'invalidated' | 'disposed' | 'duplicate-click' | 'bridge-consumed';
type Detail = { reason?: string; outcome?: 'captured' | 'canceled' | 'rejected'; operationId?: string };
type AuditEvent = Detail & { sequence: number; utc: string; kind: ReadonlyAuditKind };
type Journal = { version: 1; scope: 'normal-panel-returned-range-Value2-only'; page: string;
  selection: string; taskId: string; book: string; sheet: string; address: string;
  events: AuditEvent[]; truncated: boolean };
const KINDS: readonly ReadonlyAuditKind[] = ['opened','listeners-returned','capture-started','inputbox-called','inputbox-returned',
  'getter-attempt','getter-returned','capture-completed','invalidated','disposed','duplicate-click','bridge-consumed'];
const REASONS = ['SheetBeforeDelete','WorkbookBeforeClose','WorkbookNewSheet','WorkbookOpen','pagehide','dispose',
  'canceled','object','boolean','string','number','undefined','function','symbol','bigint'];

/** DEV observation of the actual production adapter, never a permission/receipt.
 * Each selection window owns its own key; other panes cannot overwrite it. */
export class WpsReadonlySelectionAudit {
  private readonly journal: Journal;
  private sequence = 0;
  constructor(private storage: Pick<Storage, 'setItem'>, target: { taskId: string; book: string; sheet: string; address: string }) {
    this.journal = { version: 1, scope: 'normal-panel-returned-range-Value2-only', page: PAGE,
      selection: newTaskId(), ...target, events: [], truncated: false };
    this.record('opened');
  }
  record(kind: ReadonlyAuditKind, detail: Detail = {}): void {
    if (this.journal.events.length < MAX_EVENTS) {
      // Only explicit fields, never a host exception, Range, input matrix or prompt.
      this.journal.events.push({ sequence: ++this.sequence, utc: new Date().toISOString(), kind,
        ...(detail.reason && REASONS.includes(detail.reason) ? { reason: detail.reason } : {}), ...(detail.outcome ? { outcome: detail.outcome } : {}),
        ...(detail.operationId && /^op_[a-f0-9]{32}$/.test(detail.operationId) ? { operationId: detail.operationId } : {}) });
    } else this.journal.truncated = true;
    try { this.storage.setItem(PREFIX + this.journal.selection, JSON.stringify(this.journal)); }
    catch { /* Missing terminal/gaps are UNKNOWN; diagnostics never grant a read or trigger retries. */ }
  }
}

export function loadWpsReadonlySelectionAudit(storage?: Pick<Storage, 'length' | 'key' | 'getItem'>) {
  const selections: Array<Record<string, unknown>> = [];
  let available = true;
  try {
    if (!storage) throw Error('storage-unavailable');
    for (let index = 0; index < storage.length; index++) {
      const key = storage.key(index);
      if (!key?.startsWith(PREFIX)) continue;
      try {
        const journal = JSON.parse(storage.getItem(key) ?? 'null') as Journal;
        if (!journal || journal.version !== 1 || journal.scope !== 'normal-panel-returned-range-Value2-only' ||
            !Array.isArray(journal.events) || journal.events.length > MAX_EVENTS ||
            [journal.page,journal.selection,journal.taskId,journal.book,journal.sheet,journal.address].some(value => typeof value !== 'string' || value.length > 512) ||
            journal.events.some(event => !event || !KINDS.includes(event.kind) || !Number.isInteger(event.sequence) || typeof event.utc !== 'string' || !Number.isFinite(Date.parse(event.utc)))) throw Error('invalid-journal');
        // Project explicit metadata even when local storage was manually modified.
        const events: AuditEvent[] = journal.events.map(event => ({ sequence: event.sequence, utc: new Date(event.utc).toISOString(), kind: event.kind,
          ...(event.reason && REASONS.includes(event.reason) ? { reason: event.reason } : {}),
          ...(event.outcome && ['captured','canceled','rejected'].includes(event.outcome) ? { outcome: event.outcome } : {}),
          ...(event.operationId && /^op_[a-f0-9]{32}$/.test(event.operationId) ? { operationId: event.operationId } : {}) }));
        const continuous = !journal.truncated && events.length > 0 && events[0].kind === 'opened' &&
          events.every((event, i) => event.sequence === i + 1);
        const attempts = events.filter(event => event.kind === 'getter-attempt').length;
        const successes = events.filter(event => event.kind === 'getter-returned').length;
        const started = events.filter(event => event.kind === 'capture-started').length;
        const completed = events.filter(event => event.kind === 'capture-completed').length;
        const end = [...events].reverse().find(event => ['capture-completed', 'invalidated', 'disposed'].includes(event.kind));
        const settled = continuous && started === completed && Boolean(end);
        selections.push({ version: 1, scope: journal.scope, page: journal.page, selection: journal.selection, taskId: journal.taskId,
          book: journal.book, sheet: journal.sheet, address: journal.address, events, truncated: journal.truncated,
          valueAttempts: continuous ? attempts : null, valueSuccesses: continuous ? successes : null,
          conclusion: !continuous ? 'unknown-incomplete-evidence' : !settled ? 'pending-no-terminal' :
            attempts === 0 ? 'settled-zero-instrumented-getters' : successes === attempts ? 'settled-getters-returned' : 'settled-getter-outcome-unknown',
          hostSetterCalls: null });
      } catch { selections.push({ conclusion: 'unknown-invalid-evidence', valueAttempts: null, valueSuccesses: null, hostSetterCalls: null }); }
    }
  } catch { available = false; }
  return { version: 1, purpose: 'observation-only-not-authorization',
    callCountScope: 'normal-panel WpsReadonlySelection returned Range.Value2 only; not all workbook reads or host setters',
    storageAvailable: available, selections };
}
