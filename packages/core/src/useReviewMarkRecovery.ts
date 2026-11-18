import { useEffect, useRef, useState } from 'react';
import type { ResultReviewState } from './resultReview';
import {
  reviewMarkDisposition, reviewWorkbookLocation, type ReviewMarkExecution, type ReviewMarkRecord
} from './reviewMarkRecords';

type Store<T extends ReviewMarkRecord> = {
  list(): T[];
  migrate(identity: string): void;
  owns(record: T): boolean;
};

export type ReviewMarkRecoveryOptions<T extends ReviewMarkRecord> = {
  host: 'office' | 'wps';
  identity: string | null;
  readIdentity(): string | null;
  live: ResultReviewState;
  store: Store<T>;
  load(id: string): Promise<ReviewMarkExecution>;
  canClear?(record: T): boolean;
  clear(record: T, isCurrent: () => boolean): void | Promise<void>;
  openPending(execution: ReviewMarkExecution, isCurrent: () => boolean): void | Promise<void>;
  openLive(id: string): boolean;
};

type Recovery<T> = { book: string | null; pending: ReviewMarkExecution[]; failures: T[] };
const recordKey = (record: ReviewMarkRecord) => JSON.stringify([record.identity, record.formula]);
const emptyRecovery = { book: null, pending: [], failures: [] };
const failureKey = (host: 'office' | 'wps', book: string, id: string) =>
  `excel-bro.${host}.reviewMarkFailure:${JSON.stringify([book, id])}`;
const isDismissed = (key: string) => {
  try { return globalThis.localStorage.getItem(key) === 'dismissed'; } catch { return false; }
};
const dismissFailure = (key: string) => {
  try { globalThis.localStorage.setItem(key, 'dismissed'); } catch { /* pane still closes it */ }
};

async function readExecution(load: ReviewMarkRecoveryOptions<ReviewMarkRecord>['load'], id: string) {
  try { return await load(id); } catch { return null; }
}

/** No host mutation is reachable without an exact, terminal execution receipt. */
export async function reconcileReviewMarks<T extends ReviewMarkRecord>(
  options: ReviewMarkRecoveryOptions<T>,
  isCurrent: () => boolean,
  previousFailures: Set<string>
): Promise<Recovery<T>> {
  const { identity: book, store, live } = options;
  const pending: ReviewMarkExecution[] = [];
  const failures: T[] = [];
  if (!book || !isCurrent()) return { book, pending, failures };
  store.migrate(book);
  const records = store.list().filter(record => record.identity === book && record.executionId);
  const ids = [...new Set(records.map(record => record.executionId!))];
  const executions = new Map(await Promise.all(ids.map(async id => [id, await readExecution(options.load, id)] as const)));
  for (const record of records) {
    if (!isCurrent()) break;
    const execution = executions.get(record.executionId!) ?? null;
    const disposition = reviewMarkDisposition(record, execution);
    if (!store.owns(record)) {
      previousFailures.delete(recordKey(record));
      continue;
    }
    if (disposition === 'pending' && !pending.some(item => item.operationId === execution!.operationId))
      pending.push(execution!);
    if (disposition !== 'ended' || options.canClear?.(record) === false ||
        (live.executionId === record.executionId && (live.pending || live.markerPending)) ||
        isDismissed(failureKey(options.host, book, record.executionId!))) continue;
    const key = recordKey(record);
    if (!previousFailures.has(key)) {
      try {
        await clearOwnedReviewMark(options, record, isCurrent);
        continue;
      } catch {
        if (!isCurrent() || !store.owns(record)) continue;
        previousFailures.add(key);
      }
    }
    failures.push(record);
  }
  return { book, pending, failures };
}

async function clearOwnedReviewMark<T extends ReviewMarkRecord>(
  options: ReviewMarkRecoveryOptions<T>, record: T, isCurrent: () => boolean
): Promise<void> {
  const clear = async () => {
    const dismissed = record.executionId && isDismissed(failureKey(options.host, record.identity, record.executionId));
    if (!dismissed && isCurrent() && options.store.owns(record) && options.canClear?.(record) !== false)
      await options.clear(record, isCurrent);
  };
  // Serializes deletion and its readback across panes that share the same origin.
  if (globalThis.navigator?.locks) {
    await navigator.locks.request(`excel-bro:review-mark:${recordKey(record)}`, clear);
  } else {
    await clear();
  }
}

export function useReviewMarkRecovery<T extends ReviewMarkRecord>(options: ReviewMarkRecoveryOptions<T>) {
  const { identity, live } = options;
  const current = useRef(options);
  current.current = options;
  const scope = useRef({ identity, generation: 0 });
  if (scope.current.identity !== identity) scope.current = { identity, generation: scope.current.generation + 1 };
  const generation = scope.current.generation;
  const [observation, setObservation] = useState(0);
  const [observed, setObserved] = useState<{ generation: number; result: Recovery<T> }>({ generation, result: emptyRecovery });
  const [history, setHistory] = useState<{ generation: number; row: string; text: string } | null>(null);
  const [checking, setChecking] = useState<string | null>(null);
  const previousFailures = useRef(new Set<string>());
  const dismissed = useRef(new Set<string>());
  const historyRequest = useRef(0);
  const mounted = useRef(true);
  const rescan = () => setObservation(value => value + 1);
  const isCurrent = () => Boolean(identity && mounted.current && scope.current.generation === generation &&
    current.current.readIdentity() === identity);

  useEffect(() => {
    mounted.current = true;
    const storageChanged = (event: StorageEvent) => {
      if (!event.key || event.key.includes('reviewMark')) rescan();
    };
    const becameVisible = () => { if (document.visibilityState === 'visible') rescan(); };
    window.addEventListener('focus', rescan);
    window.addEventListener('storage', storageChanged);
    document.addEventListener('visibilitychange', becameVisible);
    return () => {
      mounted.current = false;
      window.removeEventListener('focus', rescan);
      window.removeEventListener('storage', storageChanged);
      document.removeEventListener('visibilitychange', becameVisible);
    };
  }, []);

  useEffect(() => {
    let active = true;
    const valid = () => active && isCurrent();
    if (!identity) return;
    void reconcileReviewMarks(current.current, valid, previousFailures.current).then(next => {
      if (valid()) setObserved({ generation, result: next });
    });
    return () => { active = false; };
  }, [identity, generation, observation, live.executionId, live.phase, live.pending, live.decisionPending, live.markerPending]);

  const snapshot = observed.generation === generation ? observed.result : emptyRecovery;
  const failure = snapshot.book === identity ? snapshot.failures.find(record => {
    const key = failureKey(options.host, record.identity, record.executionId!);
    return !dismissed.current.has(key) && !isDismissed(key);
  }) : undefined;
  const pending = snapshot.book === identity ? snapshot.pending : [];
  const retry = async (record: T) => {
    if (!isCurrent() || checking || !options.store.owns(record)) return;
    setChecking(recordKey(record));
    try {
      const execution = await readExecution(options.load, record.executionId!);
      if (reviewMarkDisposition(record, execution) !== 'ended' || !isCurrent()) return;
      await clearOwnedReviewMark(options, record, isCurrent);
      previousFailures.current.delete(recordKey(record));
    } catch { /* Keep the original, compact retry notice. */ }
    finally {
      if (mounted.current) { setChecking(null); rescan(); }
    }
  };
  const inspectHistory = async (row: string, id: string) => {
    if (!isCurrent()) return;
    const ticket = ++historyRequest.current;
    const valid = () => isCurrent() && historyRequest.current === ticket;
    setHistory(null);
    if (options.openLive(id)) return;
    const execution = await readExecution(options.load, id);
    if (!valid()) return;
    // A marker with this ID came from a successful local receipt. This also
    // covers session-only executions that have no status endpoint.
    const identities = new Set(options.store.list().filter(item => item.executionId === id).map(item => item.identity));
    if (execution?.operationId === id && reviewWorkbookLocation(execution.workbookIdentity))
      identities.add(execution.workbookIdentity);
    if (identities.size !== 1) return;
    const [owner] = identities;
    if (owner === identity) {
      if (execution?.operationId === id && execution.workbookIdentity === identity && execution.status === 'completed' &&
          (execution.review?.state === 'pending' || execution.review?.state === 'blocked'))
        await options.openPending(execution, valid);
      else if (execution?.operationId === id && execution.workbookIdentity === identity && execution.status === 'completed' &&
          ['confirmed', 'discarded', 'retained', 'undone'].includes(execution.review?.state ?? ''))
        setHistory({ generation, row, text: '本次审阅已处理。' });
      return;
    }
    const location = reviewWorkbookLocation(owner);
    if (location) setHistory({ generation, row, text: `请回到本次执行的工作簿查看变更：${location}` });
  };
  return {
    failure,
    pending,
    checking: Boolean(checking),
    retry: () => { if (failure) void retry(failure); },
    dismiss: () => {
      if (!failure || !isCurrent()) return;
      const key = failureKey(options.host, failure.identity, failure.executionId!);
      dismissed.current.add(key);
      dismissFailure(key);
      setObserved(value => ({ ...value, result: { ...value.result,
        failures: value.result.failures.filter(item => recordKey(item) !== recordKey(failure)) } }));
    },
    openPending: (execution: ReviewMarkExecution) => {
      if (isCurrent() && execution.workbookIdentity === identity) void options.openPending(execution, isCurrent);
    },
    inspectHistory,
    historyHint: (row: string) => history?.generation === generation && history.row === row ? history.text : undefined
  };
}

/** A live confirmation/discard failure has an exact original workbook and a marker-only retry. */
export function useLiveReviewMarkFailure(
  host: 'office' | 'wps', identity: string | null, owner: { identity: string; executionId: string } | null,
  live: ResultReviewState, readIdentity: () => string | null, retryCleanup: () => Promise<boolean>
) {
  const key = owner && live.executionId === owner.executionId && identity === owner.identity
    ? failureKey(host, identity, owner.executionId)
    : null;
  const [hidden, setHidden] = useState<string | null>(null);
  const visible = Boolean(key && live.markerPending && hidden !== key && !isDismissed(key));
  const isCurrent = () => key && visible && readIdentity() === identity;
  return {
    visible,
    retry: () => { if (isCurrent() && !live.pending) void retryCleanup(); },
    dismiss: () => {
      if (!key || !isCurrent()) return;
      dismissFailure(key);
      setHidden(key);
    }
  };
}
