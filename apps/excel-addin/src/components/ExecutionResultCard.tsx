import type { ReactNode } from "react";
import "./executionResult.css";

/** Presentation only: each host supplies its own verified outcome and recovery controls. */
export function ExecutionResultCard({
  tone, title, summary, className = "", children, reviewStatus
}: {
  reviewStatus?: "conflict"|"retained"|null;
  tone: "verified" | "failed" | "executed_unverified" | "unverified" | "partial" | "undone";
  title: string;
  summary: ReactNode;
  className?: string;
  children?: ReactNode;
}) {
  const historical = reviewStatus === 'conflict' || reviewStatus === 'retained';
  if (historical) { title = reviewStatus === 'retained' ? '已保留当前内容并结束审阅' : '目标内容已变化，等待处理'; tone = 'unverified'; }
  const symbol = tone === "verified" ? "✓" : tone === "undone" ? "↶" : "!";
  return (
    <section className={`verification-card execution-result-card ${tone} ${className}`.trim()}
      aria-label="写入执行结果">
      <div className="execution-result-heading">
        <span className="execution-result-icon" aria-hidden="true">{symbol}</span>
        <strong>{title}</strong>
      </div>
      <div className="execution-result-summary">{historical ? <>执行时回读：{summary}</> : summary}</div>
      {!historical && children}
    </section>
  );
}

export function ExecutionResultDetails({ children, open = false }: { children: ReactNode; open?: boolean }) {
  return <details className="execution-result-details" open={open}>
    <summary>查看执行明细</summary>
    {children}
  </details>;
}

/** Historical prose is retained verbatim, but cannot masquerade as a current verdict. */
export function HistoricalExecutionText({status,text}:{status?:'conflict'|'retained'|null;text:string}) {
 return status ? <details><summary>执行时说明</summary><p className="message-text">{text}</p></details> : <p className="message-text">{text}</p>;
}
