import type {ExecutionLookup} from "@excel-bro/core/useExecutionLookupNotices";

const title = "暂时查不到上次修改的结果";

export function ExecutionLookupNotice({detail, busy, onDismiss, onRecheck}: {
  detail?: string;
  busy: boolean;
  onDismiss: () => void;
  onRecheck: () => void;
}) {
  return (
    <section className="execution-lookup-notice" aria-label={title}>
      <div role="status">
        <strong>{title}</strong>
        <p>你可以关闭提醒，继续查看表格。如果想核对上次修改是否完成，点『重新检查』。</p>
      </div>
      <div className="execution-lookup-actions">
        <button type="button" className="secondary-button" onClick={onDismiss}>关闭提醒</button>
        <button type="button" className="secondary-button" onClick={onRecheck} disabled={busy}>
          重新检查
        </button>
      </div>
      {detail && <details><summary>技术详情</summary><p>{detail}</p></details>}
    </section>
  );
}

export function ExecutionLookupHistory({history, detail, busy, onRecheck}: {
  history: ExecutionLookup[];
  detail: (operationId: string | null) => string | undefined;
  busy: boolean;
  onRecheck: (operationId: string | null) => void;
}) {
  if (!history.length) return null;
  return (
    <section className="execution-lookup-notice" aria-label="任务记录">
      <strong>任务记录</strong>
      <ul className="execution-lookup-history">
        {history.map(entry => (
          <li key={entry.operationId ?? "workbook"}>
            <span>{entry.active ? title : "已重新检查上次修改"}</span>
            <button type="button" className="secondary-button" disabled={busy} onClick={() => onRecheck(entry.operationId)}>
              重新检查
            </button>
            {(detail(entry.operationId) || entry.operationId) && <details>
              <summary>技术详情</summary>
              {entry.operationId && <p>{entry.operationId}</p>}
              {detail(entry.operationId) && <p>{detail(entry.operationId)}</p>}
            </details>}
          </li>
        ))}
      </ul>
    </section>
  );
}
