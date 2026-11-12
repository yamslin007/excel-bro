import { useEffect, useRef, useState } from 'react';
import type { AuthorizedTarget } from '@excel-bro/core/authorizedTarget';
import { missingQuerySources, querySourceNames, verifySourceCatalog, verifySourceSelection } from '@excel-bro/core/sourceAuthorization';
import { assertIntentCheckResponse, type IntentCheckResponse } from '../contracts';

export type SourceQueryIntent = Extract<IntentCheckResponse, { kind: 'tool_request' }>;
export interface SourceAuthorizationTask {
  id: string; conversationId: string; originalPrompt: string; intent: SourceQueryIntent;
  required: string[]; status: 'waiting' | 'deferred' | 'running' | 'completed' | 'blocked'; error?: string;
  /** Locator for offering NEW consent, never a worksheet identity or a persisted read grant. */
  freshSelectionBook?: string;
}
export interface SourceScopePickerRequest {
  required: readonly string[];
  mode?: 'native-readonly-range';
  dispose?: () => void;
  beforeCommit: (target: AuthorizedTarget) => Promise<string | null>;
  committed: (target: AuthorizedTarget) => void;
}

/** One original request, one explicit authorization commit, one continuation.
 * Only query metadata is persisted. Host object identities remain session-local.
 * Reload never invents identity evidence or automatically resumes a query. */
export function useSourceAuthorizationTask(options: {
  host: string; conversationId: string;
  conversationIds?: readonly string[];
  inspect: () => Promise<AuthorizedTarget>;
  verify?: (id: string) => Promise<boolean>;
  capture?: (id: string, target: AuthorizedTarget, required: readonly string[]) => void;
  freshSelection?: {
    supports: (intent: SourceQueryIntent) => boolean;
    open: (task: SourceAuthorizationTask) => void;
    capture: (task: SourceAuthorizationTask, target: AuthorizedTarget) => Promise<string | null>;
    verify: (task: SourceAuthorizationTask) => boolean;
    dispose: () => void;
  };
  onStateChange?: (id: string, status: SourceAuthorizationTask['status']) => void;
  resume: (task: SourceAuthorizationTask, target: AuthorizedTarget) => Promise<void>;
}) {
  const live = useRef(options); live.current = options;
  const key = `excel-bro-source-authorization-v1:${options.host}`;
  const [tasks, setTasks] = useState<SourceAuthorizationTask[]>(() => {
    try { return (JSON.parse(localStorage.getItem(key) ?? '[]') as SourceAuthorizationTask[]).filter(task => {
      assertIntentCheckResponse(task.intent);
      return typeof task.id === 'string' && typeof task.conversationId === 'string' &&
        typeof task.originalPrompt === 'string' && task.intent.kind === 'tool_request' &&
        task.intent.planningGoal === 'read_only' && Array.isArray(task.required) && task.required.every(name => typeof name === 'string');
    }).map(task => ({ ...task, status: task.status === 'completed' ? 'completed' : 'blocked',
      error: task.status === 'completed' ? undefined : '窗格已重开，原需求仍保留；缺少本次选表前的会话身份证据，未自动读取来源。' })); }
    catch { return []; }
  });
  const expected = useRef(new Map<string, AuthorizedTarget>());
  const claimed = useRef(new Set<string>());
  const [queued, setQueued] = useState<{ task: SourceAuthorizationTask; target: AuthorizedTarget } | null>(null);
  const current = [...tasks].reverse().find(task => task.conversationId === options.conversationId && task.status !== 'completed') ?? null;
  const patch = (id: string, changes: Partial<SourceAuthorizationTask>) => {
    if (changes.status) live.current.onStateChange?.(id, changes.status);
    setTasks(items => items.map(task => task.id === id ? { ...task, ...changes } : task));
  };
  useEffect(() => { try { localStorage.setItem(key, JSON.stringify(tasks.slice(-20))); } catch { /* Keep the current in-memory request; never auto-read to recover storage. */ } }, [key, tasks]);
  const conversationKey = options.conversationIds ? JSON.stringify(options.conversationIds) : null;
  useEffect(() => {
    if (!conversationKey) return;
    const alive = new Set<string>(JSON.parse(conversationKey));
    setTasks(items => items.every(task => alive.has(task.conversationId)) ? items : items.filter(task => alive.has(task.conversationId)));
  }, [conversationKey]);
  useEffect(() => {
    if (!queued) return;
    if (queued.task.conversationId !== live.current.conversationId) {
      patch(queued.task.id, { status: 'blocked', error: '已切换对话，原查询保持暂停。' });
      setQueued(null); return;
    }
    const { task, target } = queued;
    setQueued(null);
    void (async () => {
      let handedOff = false;
      try {
        const baseline = expected.current.get(task.id);
        if (task.freshSelectionBook) {
          if (!live.current.freshSelection?.verify(task)) throw new Error('本次原生选区读取已失效，请保留原查询。');
        } else {
          const fresh = await live.current.inspect();
          const error = baseline ? verifySourceSelection(baseline, fresh, task.required) : '缺少原任务的会话身份证据。';
          if (error || live.current.verify && !(await live.current.verify(task.id))) throw new Error(error ?? '来源工作表身份已失效，未继续查询。');
        }
        if (task.conversationId !== live.current.conversationId) throw new Error('已切换对话，原查询保持暂停。');
        // Authorization is resolved. Further progress/errors belong to the original
        // planning task, not a second competing source-selection card.
        handedOff = true;
        patch(task.id, { status: 'completed', error: undefined });
        await live.current.resume(task, target);
      } catch (error) {
        if (!handedOff) patch(task.id, { status: 'blocked', error: error instanceof Error ? error.message : '无法核实来源，未继续查询。' });
      }
    })();
  }, [queued, options.conversationId]);
  return {
    task: current,
    canSelect: Boolean(current && (expected.current.has(current.id) || current.freshSelectionBook && live.current.freshSelection?.supports(current.intent)) && !claimed.current.has(current.id)),
    async wait(intent: SourceQueryIntent, originalPrompt: string, requestCatalog?: AuthorizedTarget, requestFreshSelection = false): Promise<boolean> {
      if (intent.planningGoal !== 'read_only') return false;
      const target = await live.current.inspect();
      const required = querySourceNames(intent.request.arguments, target.sheets.map(sheet => sheet.name));
      const selected = target.sheets.filter(sheet => target.selected.includes(sheet.id)).map(sheet => sheet.name);
      if (!required.length || !missingQuerySources(required, selected).length) return false;
      const freshSelectionBook = requestFreshSelection && live.current.freshSelection?.supports(intent) ? requestCatalog?.fileKey ?? target.fileKey : undefined;
      if (freshSelectionBook && target.fileKey !== freshSelectionBook) throw new Error('原查询的文件已变化，未读取来源。');
      const changed = !freshSelectionBook && requestCatalog && verifySourceCatalog(requestCatalog, target, required);
      if (changed) throw new Error(changed);
      const id = intent.turnId ?? crypto.randomUUID();
      expected.current.set(id, { ...target, sheets: target.sheets.map(sheet => ({ ...sheet })), selected: [...target.selected] });
      if (!freshSelectionBook) live.current.capture?.(id, target, required);
      setTasks(items => [...items.filter(task => task.id !== id), {
        id, conversationId: live.current.conversationId, originalPrompt,
        intent: { ...intent, planningGoal: 'read_only' }, required, status: 'waiting', ...(freshSelectionBook ? { freshSelectionBook } : {})
      }]);
      return true;
    },
    defer() { if (current && current.status !== 'running') { live.current.freshSelection?.dispose(); patch(current.id, { status: 'deferred' }); } },
    show() { if (current && current.status === 'deferred') patch(current.id, { status: 'waiting' }); },
    picker(): SourceScopePickerRequest | null {
      if (!current || current.status === 'running' || claimed.current.has(current.id)) return null;
      const task = current;
      if (task.freshSelectionBook && live.current.freshSelection?.supports(task.intent)) {
        try { live.current.freshSelection.open(task); }
        catch (error) { patch(task.id, { status: 'blocked', error: error instanceof Error ? error.message : '无法建立本次只读选区确认。' }); return null; }
        return {
          required: task.required, mode: 'native-readonly-range', dispose: () => live.current.freshSelection?.dispose(),
          async beforeCommit(target) {
            if (task.conversationId !== live.current.conversationId) return '已切换对话，原查询保持暂停。';
            const issue = await live.current.freshSelection!.capture(task, target);
            if (issue) patch(task.id, { error: issue });
            return issue;
          },
          committed(target) {
            if (claimed.current.has(task.id) || task.conversationId !== live.current.conversationId || !live.current.freshSelection?.verify(task)) return;
            claimed.current.add(task.id); patch(task.id, { status: 'running', error: undefined }); setQueued({ task, target });
          }
        };
      }
      return {
        required: task.required,
        async beforeCommit(target) {
          const baseline = expected.current.get(task.id);
          const error = task.conversationId !== live.current.conversationId ? '已切换对话，原查询保持暂停。'
            : !baseline ? '缺少选表前的来源身份证据，未继续原查询。'
            : verifySourceSelection(baseline, target, task.required);
          const issue = error ?? (live.current.verify && !(await live.current.verify(task.id)) ? '来源工作表身份已变化，未继续原查询。' : null);
          if (issue) patch(task.id, { error: issue });
          return issue;
        },
        committed(target) {
          if (claimed.current.has(task.id) || task.conversationId !== live.current.conversationId) return;
          claimed.current.add(task.id);
          patch(task.id, { status: 'running', error: undefined });
          setQueued({ task, target });
        }
      };
    }
  };
}
