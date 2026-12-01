import { clarificationMessageSurfaceMode } from "@excel-bro/core/clarificationSurfaceMode";

/** Shared clarification typography and state wording; host actions remain outside. */
export function ClarificationMessageIntro({
  status,
  summary,
  question,
  reason,
  scopeLabel,
  activeInComposer = false,
  hasLocalMapping = false
}: {
  status: string;
  summary: string;
  question: string;
  reason: string;
  scopeLabel: string;
  activeInComposer?: boolean;
  hasLocalMapping?: boolean;
}) {
  const mode = clarificationMessageSurfaceMode({
    status,
    activeInComposer,
    hasLocalMapping
  });

  if (mode === "active_anchor") {
    return (
      <div className="clarification-anchor-row" data-surface-mode="active_anchor">
        <span className="clarification-anchor-badge">待确认</span>
        <p className="clarification-question">{question}</p>
        {scopeLabel && <span className="clarification-scope">{scopeLabel}</span>}
      </div>
    );
  }

  const label =
    status === "pending"
      ? "需要你确认需求"
      : status === "resolving"
        ? "正在理解你的补充"
        : status === "resolved"
          ? "需求已确认"
          : status === "invalidated"
            ? "数据范围已变化"
            : status === "unconfirmed"
              ? "需要核对数据范围"
              : status === "continued"
                ? "已重新授权并继续"
                : status === "cancelled"
                  ? "需求已取消"
                  : "需要核对需求状态";

  if (status === "resolved") {
    return (
      <div className="clarification-resolved-footprint" data-surface-mode="resolved_footprint">
        <span className="clarification-resolved-badge">✓ {label}</span>
        <p className="clarification-question">{question}</p>
        {scopeLabel && <span className="clarification-scope">{scopeLabel}</span>}
      </div>
    );
  }

  return (
    <>
      {status !== "pending" && (
        <div className="clarification-heading">
          <span>{label}</span>
        </div>
      )}
      <p className="clarification-question">{question}</p>
      <span className="clarification-scope">{scopeLabel}</span>
      {(summary || reason) && (
        <details className="clarification-context">
          <summary>查看问题说明</summary>
          {summary && <p className="clarification-summary">{summary}</p>}
          {reason && <p className="clarification-reason">{reason}</p>}
        </details>
      )}
    </>
  );
}
