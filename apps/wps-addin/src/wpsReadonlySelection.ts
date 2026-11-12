import type { AuthorizedTarget } from '@excel-bro/core/authorizedTarget';
import { parseQueryRange } from '@excel-bro/core/queryRange';
import { querySourceNames } from '@excel-bro/core/sourceAuthorization';
import { newTaskId } from '@excel-bro/core/taskResume';
import type { SourceAuthorizationTask, SourceQueryIntent } from '../../excel-addin/src/hooks/useSourceAuthorizationTask';
import { readonlyQueryRange, type QueryReadBudget, type ReadonlyQueryInput } from '../../excel-addin/src/readonlyQuery';
import type { WpsApplication, WpsRange, WpsWorkbook } from './wpsHost';
import { normalizeWpsMatrix, workbookFullName } from './wpsWorkbookReader';
import { isCompleteSourceMatrix } from './wpsComputedPlan';
import capabilities from '../../../config/capabilities.json';
import { WpsReadonlySelectionAudit } from './wpsReadonlySelectionAudit';

const EVENTS = ['SheetBeforeDelete', 'WorkbookBeforeClose', 'WorkbookNewSheet', 'WorkbookOpen'];
const OWNER_KEY = 'excel-bro-readonly-selection-listener-owner-v1';
/** Starting/stopping another listener user revokes this confirmation window.
 * Ownership is a veto only: it never proves worksheet identity or grants a read. */
export function revokeWpsReadonlySelection(): void { try { localStorage.setItem(OWNER_KEY, ''); } catch { /* No storage means no production grant. */ } }
type ApiEvents = { AddApiEventListener(name: string, callback: () => void): unknown; RemoveApiEventListener(name: string): unknown };
type Environment = { locks?: Pick<LockManager, 'request'>; storage: Pick<Storage, 'getItem' | 'setItem'>; lifecycle: Pick<Window, 'addEventListener' | 'removeEventListener'> };
const sameBook = (a: string | null | undefined, b: string | null | undefined) => Boolean(a && b && a.replace(/\\/g, '/').toLowerCase() === b.replace(/\\/g, '/').toLowerCase());
class SelectionRefusal extends Error {}
const errorText = (e: unknown) => e instanceof SelectionRefusal ? e.message : '宿主或本机授权记录不可用，未取得可用的只读结果；原查询保留。';

/** A fresh native Range confirmation, not a persistent sheet identity.
 * Values never leave this page except through the existing read_only local-result bridge.
 * No Range, matrix or positive authorization is hydrated from storage. */
export class WpsReadonlySelection {
  private task: SourceAuthorizationTask | null = null;
  private api?: ApiEvents;
  private installed: string[] = [];
  private invalid = true;
  private input?: ReadonlyQueryInput;
  private operation?: string;
  private capturing = false;
  private owner = '';
  private audit?: WpsReadonlySelectionAudit;
  private invalidate(reason: string): void {
    this.invalid = true; this.input = undefined;
    this.audit?.record('invalidated', { reason });
  }
  private readonly pagehide = () => this.invalidate('pagehide');
  constructor(private application: () => WpsApplication, private environment?: Environment) {}
  private env(): Environment {
    return this.environment ?? { locks: navigator.locks, storage: localStorage, lifecycle: window };
  }
  private lifecycle(): Environment['lifecycle'] { return this.environment?.lifecycle ?? window; }
  supports(intent: SourceQueryIntent): boolean {
    const args = intent.request.arguments, rect = parseQueryRange(args.range);
    const names = [...new Set([...(args.sheets ?? []), ...(rect?.sheet ? [rect.sheet] : [])])];
    return intent.planningGoal === 'read_only' && Boolean(intent.turnId) && intent.request.tool === 'query_table' &&
      Boolean(rect) && names.length === 1 && (!rect?.sheet || rect.sheet === names[0]);
  }
  open(task: SourceAuthorizationTask): void {
    this.dispose(); this.task = task;
    if (!this.supports(task.intent) || !task.freshSelectionBook) return;
    try {
      if (import.meta.env.DEV) this.audit = new WpsReadonlySelectionAudit(this.env().storage, {
        taskId: task.id, book: task.freshSelectionBook.replace(/\\/g, '/').split('/').pop() ?? '',
        sheet: task.required[0] ?? '', address: task.intent.request.arguments.range ?? ''
      });
      const app = this.application(), api = (app as WpsApplication & { ApiEvent?: ApiEvents }).ApiEvent;
      if (!this.env().locks?.request) throw new SelectionRefusal('当前窗格不支持跨窗格单次读取认领，无法安全继续原查询。');
      if (!api?.AddApiEventListener || !api.RemoveApiEventListener) throw new SelectionRefusal('当前宿主缺少选表失效事件接口，无法安全继续原查询。');
      this.owner = newTaskId();
      this.env().storage.setItem(OWNER_KEY, this.owner);
      this.api = api;
      for (const name of EVENTS) {
        if (api.AddApiEventListener(name, () => this.invalidate(name)) === false) throw new SelectionRefusal('无法建立选表失效监听，未读取来源。');
        this.installed.push(name);
      }
      this.lifecycle().addEventListener('pagehide', this.pagehide);
      this.invalid = false;
      this.audit?.record('listeners-returned');
    } catch (error) { this.dispose(); throw new SelectionRefusal(errorText(error)); }
  }
  dispose(): void {
    this.invalidate('dispose');
    this.audit?.record('disposed'); this.audit = undefined;
    // A stale pane must not remove listeners belonging to a newer picker.
    if (this.ownsListeners()) {
      for (const name of this.installed) { try { this.api?.RemoveApiEventListener(name); } catch { /* No read permission survives cleanup. */ } }
      try { this.env().storage.setItem(OWNER_KEY, ''); } catch { /* Invalid already. */ }
    }
    this.installed = []; this.api = undefined; this.task = null; this.operation = undefined;
    this.lifecycle().removeEventListener('pagehide', this.pagehide);
  }
  private ownsListeners(): boolean { try { return Boolean(this.owner) && this.env().storage.getItem(OWNER_KEY) === this.owner; } catch { return false; } }
  valid(task: SourceAuthorizationTask): boolean { return this.has(task.id); }
  private requireCurrent(task: SourceAuthorizationTask): WpsApplication {
    if (this.invalid || !this.ownsListeners() || this.task?.id !== task.id) throw new SelectionRefusal('选表期间工作簿、工作表或监听归属已变化，请关闭选表器后从原任务重新选择。未读取来源。');
    const app = this.application();
    if (!sameBook(workbookFullName(app.ActiveWorkbook!), task.freshSelectionBook)) throw new SelectionRefusal('当前文件与原查询不同，未读取来源。');
    return app;
  }
  async capture(task: SourceAuthorizationTask, selected: AuthorizedTarget): Promise<string | null> {
    if (this.capturing) { this.audit?.record('duplicate-click'); return '本次查询正在核实，请勿重复确认。'; }
    this.capturing = true;
    const audit = this.audit;
    let outcome: 'captured' | 'canceled' | 'rejected' = 'rejected';
    audit?.record('capture-started');
    try {
      const locks = this.env().locks;
      if (!locks) throw new SelectionRefusal('当前窗格不支持跨窗格单次读取认领，未读取来源。');
      return await locks.request(`excel-bro-readonly-selection:${task.id}`, { ifAvailable: true }, lock => {
        if (!lock) return '原查询正在另一窗格处理，未重复读取。';
        try {
          const app = this.requireCurrent(task);
          if (!sameBook(selected.fileKey, task.freshSelectionBook)) throw new SelectionRefusal('当前文件与原查询不同，未读取来源。');
          const names = selected.sheets.filter(sheet => selected.selected.includes(sheet.id)).map(sheet => sheet.name);
          const required = querySourceNames(task.intent.request.arguments, selected.sheets.map(sheet => sheet.name));
          if (required.length !== 1 || required.some(name => !names.includes(name))) throw new SelectionRefusal(`尚未选择来源工作表：${required.join('、')}。原查询仍暂停。`);
          const rect = parseQueryRange(task.intent.request.arguments.range)!;
          const budget = { rows: Math.min(capabilities.queryTable.maxRows, capabilities.wpsRead.maxRows), cells: Math.min(capabilities.queryTable.maxCells, capabilities.wpsRead.maxCells) };
          const address = readonlyQueryRange(rect.startRow, rect.startColumn, rect.rowCount, rect.columnCount, budget);
          if (rect.columnCount > capabilities.wpsRead.maxColumns) throw new SelectionRefusal('查询区域超过宿主读取限额。');
          const key = `excel-bro-readonly-selection-attempt-v1:${task.id}`;
          if (this.env().storage.getItem(key)) throw new SelectionRefusal('原查询已在本机取得或尝试读取；不会重复读取。请查看原结果，若结果丢失请保留现场。');
          if (typeof app.InputBox !== 'function') throw new SelectionRefusal('当前宿主没有提供原生选区框，未读取来源。');
          audit?.record('inputbox-called');
          const returned = app.InputBox(`本次只读取「${required[0]}」!${address}。请选择该区域并确定；取消不读取。`, '确认原查询读取区域', `'${required[0].replace(/'/g, "''")}'!${address}`, 0, 0, '', 0, 8);
          audit?.record('inputbox-returned', { reason: returned === false ? 'canceled' : typeof returned });
          if (returned === false) { outcome = 'canceled'; return '已取消原生选区确认，原查询保留，未读取来源。'; }
          if (!returned || typeof returned !== 'object') throw new SelectionRefusal('宿主未返回可核实的区域，未读取来源。');
          const range = returned as WpsRange & { Parent?: { Name?: string; Parent?: WpsWorkbook }; Areas?: { Count?: number } };
          const parent = range.Parent, book = parent?.Parent;
          const actualAddress = typeof range.Address === 'function' ? range.Address.call(range) : range.Address;
          const actual = parseQueryRange(actualAddress);
          if (!book || book.Name !== selected.name || !sameBook(workbookFullName(book), task.freshSelectionBook) || parent?.Name !== required[0] ||
              !actual || actual.sheet && actual.sheet !== required[0] || range.Areas && range.Areas.Count !== 1 ||
              actual.startRow !== rect.startRow || actual.startColumn !== rect.startColumn || actual.rowCount !== rect.rowCount || actual.columnCount !== rect.columnCount ||
              Number(range.Rows?.Count) !== rect.rowCount || Number(range.Columns?.Count) !== rect.columnCount ||
              Number(range.Row) !== rect.startRow || Number(range.Column) !== rect.startColumn) throw new SelectionRefusal('返回的工作簿、来源表或区域与原查询不同，未读取来源。');
          this.requireCurrent(task);
          // Atomic cross-pane claim + durable attempt BEFORE getter. A crash is unknown,
          // never permission to repeat. Storage holds no cell values or recovery receipts.
          this.env().storage.setItem(key, JSON.stringify({ taskId: task.id, state: 'getter-attempt', utc: new Date().toISOString(), sheet: required[0], address, valueAttempts: 1, valueSuccesses: 0 }));
          // No await, re-acquisition by name/index or deferred Range closure here.
          audit?.record('getter-attempt');
          const raw = range.Value2;
          audit?.record('getter-returned');
          this.env().storage.setItem(key, JSON.stringify({ taskId: task.id, state: 'getter-returned', utc: new Date().toISOString(), sheet: required[0], address, valueAttempts: 1, valueSuccesses: 1 }));
          this.requireCurrent(task);
          if (!isCompleteSourceMatrix(raw, rect.rowCount, rect.columnCount)) throw new SelectionRefusal('宿主未返回完整的查询矩阵，本次读取不再重试。');
          this.input = { range: address, values: normalizeWpsMatrix(raw, rect.rowCount, rect.columnCount) };
          this.env().storage.setItem(key, JSON.stringify({ taskId: task.id, state: 'captured', utc: new Date().toISOString(), sheet: required[0], address, valueAttempts: 1, valueSuccesses: 1 }));
          outcome = 'captured';
          return null;
        } catch (error) { this.input = undefined; return errorText(error); }
      });
    } catch (error) { return errorText(error); }
    finally { this.capturing = false; audit?.record('capture-completed', { outcome }); }
  }
  has(taskId: string): boolean { return this.task?.id === taskId && Boolean(this.input) && !this.invalid && this.ownsListeners(); }
  /** Only called by a formally read_only bridge, after exact target fencing. */
  read(taskId: string, operationId: string, sheet: string, address: string | undefined, budget: QueryReadBudget): ReadonlyQueryInput {
    const task = this.task;
    if (!task || !this.has(taskId) || this.operation && this.operation !== operationId) throw new SelectionRefusal('本次只读选区材料已失效，不会重新读取工作表。');
    this.requireCurrent(task);
    if (sheet !== task.required[0] || address !== this.input!.range) throw new SelectionRefusal('工具读取目标与原查询不一致。');
    const rect = parseQueryRange(address)!;
    readonlyQueryRange(rect.startRow, rect.startColumn, rect.rowCount, rect.columnCount, budget);
    this.operation = operationId;
    this.audit?.record('bridge-consumed', { operationId });
    return { range: this.input!.range, values: this.input!.values.map(row => [...row]) };
  }
}
