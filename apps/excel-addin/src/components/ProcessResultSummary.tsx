import type { ProcessOutcomeInput } from "@excel-bro/core/processOutcome";
import { processOutcomeSummary } from "@excel-bro/core/processOutcome";
import "./processResultSummary.css";

/**
 * 结果摘要 —— 过程框之外的真实回执结论行（Excel / WPS 共用）。
 *
 * 与统一写入回执卡（`ExecutionResultCard`）和底部审阅栏（`ResultReviewBar`）协同去重：
 * - 独立存在时（无 `ExecutionResultCard`）完整展示「改了哪里 / 验证结果 / 下一步」；
 * - 同轮已有 `ExecutionResultCard` 时（`dedupeWithReceiptCard = true`），不再重复渲染
 *   「改了哪里」与「验证结果」；若底部 `ResultReviewBar` 正处于 `reviewing` 展开态
 *   （`suppressWhileReviewDockOpen = true`），视觉上收起重复指路语，仅保留无障碍状态节点。
 */
export function ProcessResultSummary({
  input,
  reviewStatus,
  dedupeWithReceiptCard = false,
  suppressWhileReviewDockOpen = false,
  className = ""
}: {
  input: ProcessOutcomeInput;
  reviewStatus?: "conflict" | "retained" | null;
  dedupeWithReceiptCard?: boolean;
  suppressWhileReviewDockOpen?: boolean;
  className?: string;
}) {
  const summary = processOutcomeSummary(input);
  if (!summary) return null;
  const { changedWhere, verification, nextStep } = summary;
  const hideVisualWhileDockOpen =
    dedupeWithReceiptCard &&
    !reviewStatus &&
    ((suppressWhileReviewDockOpen && input.phase === "reviewing") ||
      input.phase === "confirmed");

  return (
    <section
      className={`process-result-summary ${hideVisualWhileDockOpen ? "sr-only " : ""}${className}`.trim()}
      aria-label="本次结果摘要"
      data-outcome-phase={input.phase}
    >
      {!dedupeWithReceiptCard && changedWhere && (
        <p data-result-line="changed">{changedWhere}</p>
      )}
      {!dedupeWithReceiptCard && verification && (
        <p data-result-line="verification">
          {reviewStatus ? `执行时回读：${verification}` : verification}
        </p>
      )}
      <p data-result-line="next">
        {reviewStatus === "conflict"
          ? "目标内容已变化，等待处理"
          : reviewStatus === "retained"
            ? "已保留当前内容并结束审阅"
            : nextStep}
      </p>
    </section>
  );
}

export default ProcessResultSummary;
