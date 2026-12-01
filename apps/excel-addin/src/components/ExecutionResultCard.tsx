import type { ReactNode } from "react";
import type { RangeChangeReview } from "@excel-bro/core/changeReview";
import { buildCompactExecutionChangeHeadline } from "@excel-bro/core/executionReceiptView";
import "./executionResult.css";

/** Presentation only: each host supplies its own verified outcome and recovery controls. */
export function ExecutionResultCard({
  tone,
  title,
  actionTitle,
  summary,
  reviews,
  headerAction,
  auxiliaryAction,
  className = "",
  children,
  reviewStatus
}: {
  reviewStatus?: "conflict" | "retained" | null;
  tone: "verified" | "failed" | "executed_unverified" | "unverified" | "partial" | "undone";
  title: string;
  /** 具体动作标题（如 `向「汇总表」B1 写入 222`），让用户一眼看懂执行了什么操作。 */
  actionTitle?: string | null;
  summary: ReactNode;
  /** 本次真实回读对照（仅提取定位与计数，不含任何单元格内容）。 */
  reviews?: readonly RangeChangeReview[] | null;
  /** L0 行内快捷动作（如「定位单元格」），与改动区域同行排布避免额外占行。 */
  headerAction?: ReactNode;
  /** 底部低频辅助动作（如弱化的「保存为工具」），排在变更明细行右侧，不抢「撤销」焦点。 */
  auxiliaryAction?: ReactNode;
  className?: string;
  children?: ReactNode;
}) {
  const historical = reviewStatus === "conflict" || reviewStatus === "retained";
  if (historical) {
    title = reviewStatus === "retained" ? "已保留当前内容并结束审阅" : "目标内容已变化，等待处理";
    tone = "unverified";
  }
  const symbol = tone === "verified" ? "✓" : tone === "undone" ? "↶" : "!";
  const headline = !historical && tone !== "undone" ? buildCompactExecutionChangeHeadline(reviews) : null;
  const inlineSummary = Boolean(headline?.locationLine);
  const concreteTitle = !historical && tone !== "undone" && actionTitle?.trim() ? actionTitle.trim() : null;

  return (
    <section
      className={`verification-card execution-result-card ${tone} ${className}`.trim()}
      aria-label="写入执行结果"
    >
      <div className="execution-result-heading">
        <span className="execution-result-icon" aria-hidden="true">{symbol}</span>
        <strong>{concreteTitle ?? title}</strong>
        {concreteTitle ? (
          <span className="execution-result-status-pill">
            {title}
            {inlineSummary && <> · {summary}</>}
          </span>
        ) : (
          inlineSummary && (
            <span className="execution-result-summary is-inline">{summary}</span>
          )
        )}
      </div>
      {inlineSummary ? (
        <div className="execution-result-target-row">
          <span className="execution-result-location">{headline!.locationLine}</span>
          {headerAction}
        </div>
      ) : (
        <>
          <div className="execution-result-summary">
            {historical ? <>执行时回读：{summary}</> : summary}
          </div>
          {!historical && headerAction}
        </>
      )}
      {!historical && children}
      {!historical && auxiliaryAction && (
        <div className="execution-result-aux-row">
          {auxiliaryAction}
        </div>
      )}
    </section>
  );
}

export function ExecutionResultDetails({
  children,
  open = false,
  label = "变更明细",
  auditNote
}: {
  children: ReactNode;
  open?: boolean;
  label?: string;
  auditNote?: string | null;
}) {
  return (
    <details className="execution-result-details" open={open}>
      <summary>{label}</summary>
      {children}
      {auditNote && <p className="execution-audit-note">{auditNote}</p>}
    </details>
  );
}

/** Historical prose is retained verbatim, but cannot masquerade as a current verdict. */
export function HistoricalExecutionText({
  status,
  text
}: {
  status?: "conflict" | "retained" | null;
  text: string;
}) {
  return status ? (
    <details className="historical-execution-prose">
      <summary>执行时说明</summary>
      <p className="message-text">{text}</p>
    </details>
  ) : (
    <p className="message-text">{text}</p>
  );
}
