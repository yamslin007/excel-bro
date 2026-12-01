import type { ReviewMarkExecution } from '@excel-bro/core/reviewMarkRecords';

export function ReviewMarkRecoveryNotice({ failure, pending, busy, onClear, onDismiss, onOpen }: {
  failure: boolean;
  pending: ReviewMarkExecution[];
  busy: boolean;
  onClear(): void;
  onDismiss(): void;
  onOpen(execution: ReviewMarkExecution): void;
}) {
  if (!failure && pending.length === 0) return null;
  return <section className="execution-lookup-notice" aria-label="审阅高亮">
    {failure && <>
      <p role="status">本次审阅高亮未能清除。你可以保留这些高亮，也可以清除。清除只移除审阅高亮，单元格内容会保留。</p>
      <div className="execution-lookup-actions">
        <button type="button" className="secondary-button" disabled={busy} onClick={onClear}>清除高亮</button>
        <button type="button" className="secondary-button" onClick={onDismiss}>关闭提醒</button>
      </div>
    </>}
    {pending.map(execution => <div key={execution.operationId} className="execution-lookup-actions">
      <span>有变更待审阅</span>
      <button type="button" className="secondary-button" disabled={busy} onClick={() => onOpen(execution)}>查看变更</button>
    </div>)}
  </section>;
}

export function ReviewMarkHistoryAction({ hint, disabled, onOpen }: {
  hint?: string;
  disabled: boolean;
  onOpen(): void;
}) {
  return <div className="execution-result-summary execution-locate-action">
    <button
      type="button"
      className="execution-aux-link"
      aria-label="查看变更"
      title="在表格中定位本次改动的单元格"
      disabled={disabled}
      onClick={onOpen}
    >
      定位单元格
    </button>
    {hint && <p role="status" style={{ overflowWrap: 'anywhere' }}>{hint}</p>}
  </div>;
}
