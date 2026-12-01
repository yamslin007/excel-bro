import { useEffect, useRef, useState } from 'react';
import { ResultReview, type ResultReviewReceipt, type ResultReviewState } from '@excel-bro/core/resultReview';

/** Release the actual host pane only after its external exit command is available. */
export type CompactPane<C = unknown> = (
  exit: () => Promise<void>, copy: C | undefined, fallback: (issue: string) => void,
  ownsComparison?: () => boolean, navigation?: CompactPaneNavigation
) => Promise<(() => Promise<void>) | { panelExit: string } | undefined>;

/**
 * 多表任务里「对比哪一张」的上下文。
 *
 * 条自己只画下拉与前后箭头、只报告点了第几张；真正的切表仍然走完整那条已验证的
 * `select_copy_sheet`（重算并复核两侧视口），所以切表动作由这里注入。
 */
export interface CompactPaneNavigation {
  sheets: readonly string[];
  selected: string;
  switchSheet?(sheet: string): Promise<unknown>;
}

// Only the local adapter's validated diagnostics may be attached to a returned review.
export class ComparisonMountError extends Error {
  constructor(message: string, readonly diagnostic: string) { super(message); }
}

type Session = {key: string; opened: Promise<boolean>; restore?: () => Promise<void>; exiting?: Promise<void>};

export function useCompactComparison<B, R extends ResultReviewReceipt, M, C>(
  review: ResultReview<B, R, M, C>, state: ResultReviewState, compactPane: CompactPane<C>,
  mountFailure: 'keepComparison' | 'returnToReview' = 'keepComparison',
  canMount?: (copy: C | undefined) => boolean
) {
  const session = useRef<Session | null>(null);
  const [hostHidden, setHostHidden] = useState(false);
  const [stripIssue, setStripIssue] = useState<string | undefined>();
  const [panelExit, setPanelExit] = useState<string | undefined>();
  const [mountDiagnostic, setMountDiagnostic] = useState<{key: string; text: string}>();
  const [mounting, setMounting] = useState<Session>();

  async function restore(current: Session) {
    if (session.current === current) {
      session.current = null;
      setHostHidden(false);
      setPanelExit(undefined);
    }
    const showPane = current.restore;
    current.restore = undefined;
    await showPane?.();
  }

  useEffect(() => {
    const current = session.current;
    if (current && (state.phase !== 'reviewing' || current.key !== state.key)) void restore(current);
  }, [state.phase, state.key]);
  useEffect(() => () => {
    if (session.current) void restore(session.current);
  }, [review]);

  async function exit() {
    const current = session.current;
    if (!current) {
      const snapshot = review.getSnapshot();
      if (snapshot.key && snapshot.comparing) await ResultReview.prototype.exitComparison.call(review, snapshot.key);
      return;
    }
    current.exiting ??= (async () => {
      try {
        if (await current.opened && session.current === current && review.getSnapshot().key === current.key)
          await ResultReview.prototype.exitComparison.call(review, current.key);
      } finally {
        if (session.current === current) await restore(current);
      }
    })();
    await current.exiting;
  }

  function compare(sheet?: string) {
    const snapshot = review.getSnapshot();
    if (!snapshot.key || snapshot.pending || snapshot.phase !== 'reviewing') return;
    if (snapshot.comparing) return review.compare(snapshot.key, sheet);
    if (session.current) return;
    const current: Session = {
      key: snapshot.key, opened: Promise.resolve(false)
    };
    session.current = current;
    setMounting(current);
    setStripIssue(undefined);
    setMountDiagnostic(undefined);
    current.opened = (async () => {
      try {
        const opened = await review.compare(current.key, sheet);
        const after = review.getSnapshot();
        const copy = review.getComparisonCopy();
        if (!opened || after.notice || (canMount ? !canMount(copy) : after.comparisonHelp?.layout)) {
          await restore(current);
          return opened;
        }
        if (session.current !== current || after.key !== current.key || after.phase !== 'reviewing' || !after.comparing) {
          await restore(current);
          return false;
        }
        const ownsComparison = () => {
          const live = review.getSnapshot();
          return session.current === current && live.key === current.key && live.phase === 'reviewing' && live.comparing;
        };
        const mounted = await compactPane(async () => {
          if (session.current === current) await exit();
        }, copy, issue => {
          if (session.current === current) { setStripIssue(issue); setHostHidden(false); }
        }, ownsComparison, {
          sheets: state.comparisonSheets ?? [], selected: state.comparisonSheet ?? '',
          switchSheet: async sheet => {
            // 只有仍然由这次会话拥有、且仍在对比，才允许切；切完状态里的
            // `comparisonSheet` 会由 `review.compare` 更新，面板不会和条说法不一致。
            const live = review.getSnapshot();
            if (session.current !== current || live.key !== current.key || !live.comparing) return false;
            return review.compare(current.key, sheet);
          }
        });
        if (typeof mounted === 'function') current.restore = mounted;
        if (session.current !== current || review.getSnapshot().key !== current.key) {
          await restore(current);
          return false;
        }
        if (typeof mounted === 'function') {
          setHostHidden(true);
        } else if (mounted && typeof mounted !== 'function') {
          setPanelExit(mounted.panelExit);
        } else if (mountFailure === 'returnToReview') {
          throw new Error('对比栏未能打开。');
        } else {
          await restore(current);
        }
        return opened;
      } catch (error) {
        const live = review.getSnapshot();
        if (session.current === current && live.key === current.key && live.phase === 'reviewing' && live.comparing) {
          if (mountFailure === 'returnToReview') {
            // exit() waits for this very promise. Park the verified pair directly.
            const refusal = error instanceof ComparisonMountError ? error : undefined;
            const reason = refusal?.message;
            if (refusal) setMountDiagnostic({key: current.key, text: refusal.diagnostic});
            const parked = await review.exitComparison(current.key, ['对比栏未能打开，已返回原表。你可以继续核对本次修改。', reason]
              .filter(Boolean).join(' '));
            if (!parked && reason && session.current === current && review.getSnapshot().key === current.key)
              setStripIssue(reason);
          } else {
            setStripIssue(error instanceof Error ? error.message : '原生对比条未就绪，审阅面板已保留。');
          }
        }
        await restore(current);
        return false;
      } finally {
        setMounting(active => active === current ? undefined : active);
      }
    })();
    return current.opened;
  }
  const stripDiagnostic = state.phase === 'reviewing' && mountDiagnostic?.key === state.key ? mountDiagnostic?.text : undefined;
  return {compare, exit, hostHidden, stripIssue, panelExit, stripDiagnostic, mounting: Boolean(mounting)};
}
