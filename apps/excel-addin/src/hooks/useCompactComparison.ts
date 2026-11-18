import { useEffect, useRef, useState } from 'react';
import { ResultReview, type ResultReviewReceipt, type ResultReviewState } from '@excel-bro/core/resultReview';

/** Release the actual host pane only after its external exit command is available. */
export type CompactPane<C = unknown> = (exit: () => Promise<void>, copy: C | undefined, fallback: (issue: string) => void) => Promise<(() => Promise<void>) | undefined>;

type Session = {key: string; opened: Promise<boolean>; restore?: () => Promise<void>; exiting?: Promise<void>};

export function useCompactComparison<B, R extends ResultReviewReceipt, M, C>(
  review: ResultReview<B, R, M, C>, state: ResultReviewState, compactPane: CompactPane<C>
) {
  const session = useRef<Session | null>(null);
  const [hostHidden, setHostHidden] = useState(false);
  const [stripIssue, setStripIssue] = useState<string | undefined>();

  async function restore(current: Session) {
    if (session.current === current) {
      session.current = null;
      setHostHidden(false);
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
    setStripIssue(undefined);
    current.opened = (async () => {
      try {
        const opened = await review.compare(current.key, sheet);
        const after = review.getSnapshot();
        if (!opened || after.notice || after.comparisonHelp?.layout) { await restore(current); return opened; }
        current.restore = await compactPane(async () => {
          if (session.current === current) await exit();
        }, review.getComparisonCopy(), issue => {
          if (session.current === current) { setStripIssue(issue); setHostHidden(false); }
        });
        if (session.current !== current || review.getSnapshot().key !== current.key) {
          await restore(current);
          return false;
        }
        if (current.restore) setHostHidden(true);
        // An unverified viewport or sync switch needs a visible explanation and exit action.
        if (!opened || after.notice || after.comparisonHelp?.layout || !current.restore) await restore(current);
        return opened;
      } catch (error) {
        if (session.current === current) setStripIssue(error instanceof Error ? error.message : '原生对比条未就绪，审阅面板已保留。');
        await restore(current);
        return false;
      }
    })();
    return current.opened;
  }
  return {compare, exit, hostHidden, stripIssue};
}
