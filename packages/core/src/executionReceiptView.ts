/**
 * 写入结果「单信封回执」与具体动作描述判据 —— Excel / WPS 共用纯函数。
 *
 * 复用 `changeReviewSummary` 与 `canClaimWriteSuccess` 的同一份诚实口径：
 * - 只有 `applied` 状态的真实变更才可归入简洁通过态；
 * - 任何 `executed_unverified` / `failed` / `partial` / `unverified` / `readback_failed` / `conflict`
 *   均强制展开明细（`autoExpandDetails === true`），绝不隐藏风险或假报改动数；
 * - 泛化编译器标题（如「按指定区域生成编辑计划」）自动转译为用户可读的具体动作描述，
 *   并消除外层消息、卡片标题与副标题之间的重复复读；
 * - 正常成功态的内部技术审计说明收进折叠明细，恢复限制或状态未核对等真实风险保持 L0 显式露出。
 */

import {
  canClaimWriteSuccess,
  changeReviewSummary,
  type RangeChangeReview
} from "./changeReview";
import { redactCredentials } from "./redact";

export type ExecutionReceiptTone =
  | "verified"
  | "failed"
  | "executed_unverified"
  | "unverified"
  | "partial"
  | "undone";

export interface CompactExecutionChangeHeadline {
  /** L0 单行定位与真实改动格数摘要（如 `汇总!B2:D4 · 改动 9 格`）；无已证实改动时为 `null`。 */
  locationLine: string | null;
  /** 所有区域是否均已通过 `canClaimWriteSuccess`。 */
  allRegionsVerified: boolean;
  /** 已证实改动格数合计。 */
  verifiedChangedCells: number;
  /** 涉及总格数合计。 */
  totalCells: number;
}

export interface ReadablePlanActionLike {
  type: string;
  sheet?: string;
  sheetName?: string;
  range?: string;
  values?: readonly unknown[];
  formulas?: readonly unknown[];
}

export interface ReadablePlanPresentation {
  /** 用户可读的具体动作标题（如 `向「汇总表」B1 写入 222`）。 */
  title: string;
  /** 去重后的补充摘要；与 `title` 重复或为空时返回 `null`，避免连印两遍。 */
  summary: string | null;
}

export interface ExecutionReceiptProse {
  /** 仅在存在真实恢复限制、未完整核对或阻塞时非空（L0 显式展示）。 */
  visibleWarning: string | null;
  /** 正常成功态的底层审计与断点说明（收进 `▸ 变更明细`，避免 140 字技术黑话霸屏）。 */
  auditDetail: string | null;
}

const MAX_INLINE_REGIONS = 2;

const GENERIC_PLAN_TITLES = new Set([
  "按指定区域生成编辑计划",
  "按顺序写入指定常量",
  "生成编辑计划",
  "执行编辑计划"
]);

function shortScalarText(value: unknown, limit = 22): string {
  if (value === null || value === undefined || value === "") return "空值";
  const clean = redactCredentials(String(value).replace(/[\r\n]+/g, " ").trim());
  if (!clean) return "空值";
  return clean.length <= limit ? clean : `${clean.slice(0, limit - 1)}…`;
}

function countMatrixCells(matrix: readonly unknown[] | undefined): number {
  if (!matrix || matrix.length === 0) return 0;
  return matrix.reduce<number>((sum, row) => sum + (Array.isArray(row) ? row.length : 0), 0);
}

export function describeConcretePlanAction(action: ReadablePlanActionLike): string {
  const rawSheet = (action.sheet ?? action.sheetName ?? "").trim();
  const safeSheet = redactCredentials(rawSheet);
  const sheet = safeSheet.length <= 24 ? safeSheet : `${safeSheet.slice(0, 23)}…`;
  const range = (action.range ?? "").trim();
  const target = sheet ? `「${sheet}」${range ? range : ""}` : range || "目标区域";

  if (action.type === "deleteWorksheet") {
    return sheet ? `删除工作表「${sheet}」` : "删除指定工作表";
  }
  if (action.type === "clearRange") {
    return `清空${target}`;
  }
  if (action.type === "writeFormulas") {
    const cells = countMatrixCells(action.formulas);
    const firstRow = Array.isArray(action.formulas?.[0]) ? action.formulas[0] : null;
    const first = firstRow?.[0];
    if (first) {
      const sample = shortScalarText(first, 24);
      return cells <= 1
        ? `向${target} 写入公式 ${sample}`
        : `向${target} 写入公式 ${sample}（${cells} 格）`;
    }
    return cells > 1 ? `向${target} 写入 ${cells} 个公式` : `向${target} 写入公式`;
  }
  if (action.type === "writeValues") {
    const cells = countMatrixCells(action.values);
    const firstRow = Array.isArray(action.values?.[0]) ? action.values[0] : null;
    if (firstRow && firstRow.length > 0) {
      const sample = shortScalarText(firstRow[0], 22);
      return cells <= 1
        ? `向${target} 写入 ${sample}`
        : `向${target} 写入 ${sample}（${cells} 格）`;
    }
    return cells > 1 ? `向${target} 写入 ${cells} 个值` : `向${target} 写入值`;
  }
  if (
    action.type === "setNumberFormat" ||
    action.type === "setFillColor" ||
    action.type === "setFont" ||
    action.type === "setBorders" ||
    action.type === "setAlignment" ||
    action.type === "resizeRange"
  ) {
    return `设置${target} 的格式`;
  }
  return `修改${target}`;
}

export function formatReadablePlanTitle(plan: {
  title?: string | null;
  summary?: string | null;
  actions?: readonly ReadablePlanActionLike[] | null;
}): ReadablePlanPresentation {
  const rawTitle = (plan.title ?? "").trim();
  const rawSummary = (plan.summary ?? "").trim();
  const actions = plan.actions ?? [];

  let title = rawTitle;
  if ((!title || GENERIC_PLAN_TITLES.has(title)) && actions.length > 0) {
    const first = describeConcretePlanAction(actions[0]);
    const derived = actions.length === 1 ? first : `${first} 等 ${actions.length} 步写入`;
    title = derived.length <= 96 ? derived : `${derived.slice(0, 95)}…`;
  }
  if (!title) title = "执行表格修改";

  const isDuplicateSummary =
    !rawSummary ||
    rawSummary === rawTitle ||
    rawSummary === title ||
    GENERIC_PLAN_TITLES.has(rawSummary);

  return {
    title,
    summary: isDuplicateSummary ? null : rawSummary
  };
}

/**
 * 判断外层助手消息正文是否只是在原样复读计划标题/摘要（消除同一卡片三连复读）。
 */
export function shouldSuppressDuplicatePlanText(
  messageText: string | null | undefined,
  plan: {
    title?: string | null;
    summary?: string | null;
    actions?: readonly ReadablePlanActionLike[] | null;
  } | null | undefined
): boolean {
  if (!plan) return false;
  const trimmed = (messageText ?? "").trim();
  if (!trimmed) return true;
  const readable = formatReadablePlanTitle(plan);
  return (
    trimmed === (plan.title ?? "").trim() ||
    trimmed === (plan.summary ?? "").trim() ||
    trimmed === readable.title ||
    GENERIC_PLAN_TITLES.has(trimmed)
  );
}

/**
 * 将写入回执说明拆分为「L0 必读风险提示」与「折叠审计详情」：
 * - 只有真实限制（如不支持跨重启续跑、恢复点未核实、执行后状态未能完整核对）才在卡片外层显式提示；
 * - 常规成功时的撤销数据计数、断点登记说明、未生成副本说明全部收入 `▸ 变更明细`。
 */
export function buildExecutionReceiptProse(input: {
  planTitle: string;
  actionCount: number;
  verificationPhrase: string;
  undoRangeCount?: number | null;
  postStateComplete?: boolean;
  recoveryLimitation?: string | null;
  recoveryNotice?: string | null;
  recoveryBlockedWarning?: string | null;
  directResultNotice?: string | null;
}): ExecutionReceiptProse {
  const warnings: string[] = [];
  if (input.undoRangeCount !== null && input.undoRangeCount !== undefined && input.postStateComplete === false) {
    warnings.push("已保留本次执行捕获的数据，但执行后状态未能完整核对，暂不能直接撤销。");
  }
  if (input.recoveryBlockedWarning?.trim()) {
    warnings.push(input.recoveryBlockedWarning.trim());
  }
  if (input.recoveryLimitation?.trim()) {
    warnings.push(input.recoveryLimitation.trim());
  }

  const audits: string[] = [
    `「${input.planTitle}」已执行 ${input.actionCount} 步${input.verificationPhrase}。`
  ];
  if (input.undoRangeCount !== null && input.undoRangeCount !== undefined && input.postStateComplete !== false) {
    audits.push(`已记录 ${input.undoRangeCount} 项本次执行撤销数据，并已核对执行后状态。`);
  }
  if (input.recoveryNotice?.trim()) {
    audits.push(input.recoveryNotice.trim());
  }
  if (input.directResultNotice?.trim()) {
    audits.push(input.directResultNotice.trim());
  }

  return {
    visibleWarning: warnings.length > 0 ? warnings.join(" ") : null,
    auditDetail: audits.join("")
  };
}

export function buildCompactExecutionChangeHeadline(
  reviews: readonly RangeChangeReview[] | null | undefined
): CompactExecutionChangeHeadline {
  if (!reviews || reviews.length === 0) {
    return {
      locationLine: null,
      allRegionsVerified: true,
      verifiedChangedCells: 0,
      totalCells: 0
    };
  }
  const summaries = reviews.map(changeReviewSummary);
  const allRegionsVerified = reviews.every((review) => canClaimWriteSuccess(review.status));
  const verifiedChangedCells = summaries.reduce(
    (sum, item) => (canClaimWriteSuccess(item.status) ? sum + item.changedCount : sum),
    0
  );
  const totalCells = summaries.reduce((sum, item) => sum + item.totalCount, 0);

  const regionLabels = summaries.map((item) => `${item.sheet}!${item.range}`);
  const prefix =
    regionLabels.length <= MAX_INLINE_REGIONS
      ? regionLabels.join("、")
      : `${regionLabels.slice(0, MAX_INLINE_REGIONS).join("、")} 等 ${regionLabels.length} 处`;

  if (!allRegionsVerified) {
    return {
      locationLine: `${prefix} · 含未核对区域`,
      allRegionsVerified: false,
      verifiedChangedCells,
      totalCells
    };
  }
  return {
    locationLine: `${prefix} · 改动 ${verifiedChangedCells} 格`,
    allRegionsVerified: true,
    verifiedChangedCells,
    totalCells
  };
}

/**
 * 写入回执卡内的「变更明细」是否默认自动展开：
 * - 正常全部验证通过（`verified`）或已撤销（`undone`）且所有区域均 `applied` 时默认收起（`false`），首屏极简；
 * - 含任何未独立验证、失败、部分执行、回读失败或目标冲突时，强制自动展开（`true`）。
 */
export function shouldAutoExpandExecutionReceiptDetails(input: {
  tone: ExecutionReceiptTone;
  reviews?: readonly RangeChangeReview[] | null;
  reviewStatus?: "conflict" | "retained" | null;
}): boolean {
  if (input.reviewStatus === "conflict") return true;
  if (input.tone !== "verified" && input.tone !== "undone") return true;
  if (input.reviews && input.reviews.some((review) => !canClaimWriteSuccess(review.status))) {
    return true;
  }
  return false;
}

export interface MergeableActivityLogLike<Step = { id?: string }, Trace = { id?: string }> {
  steps: Step[];
  totalMs: number;
  pausedMs?: number;
  waitingMs?: number;
  traces?: Trace[];
  timelineStartedAt?: number;
}

/**
 * 展示层「一问一卡」过程合并（不改动底层持久消息与执行账本 operationId）：
 * 将已完成的需求规划步骤与本机写入/回读步骤串成同一条时间线，消除上下两张白卡与双「已完成」栏。
 */
export function mergeTurnActivityLogs<
  Step extends { id?: string },
  Trace extends { id?: string },
  Log extends MergeableActivityLogLike<Step, Trace>
>(planLog: Log | null | undefined, execLog: Log | null | undefined): Log | undefined {
  if (!planLog || planLog.steps.length === 0) return execLog ?? undefined;
  if (!execLog || execLog.steps.length === 0) return planLog;

  const execIds = new Set(execLog.steps.map((step) => step.id).filter(Boolean));
  const prefixSteps = planLog.steps.filter((step) => !step.id || !execIds.has(step.id));
  const combinedTraces = (() => {
    const first = planLog.traces ?? [];
    const second = execLog.traces ?? [];
    if (first.length === 0 && second.length === 0) return execLog.traces;
    const seen = new Set<string>();
    const merged: Trace[] = [];
    for (const item of [...first, ...second]) {
      const key = item.id ?? "";
      if (key && seen.has(key)) continue;
      if (key) seen.add(key);
      merged.push(item);
    }
    return merged;
  })();

  const pausedMs = (planLog.pausedMs ?? 0) + (execLog.pausedMs ?? 0);
  const waitingMs = (planLog.waitingMs ?? 0) + (execLog.waitingMs ?? 0);

  return {
    ...execLog,
    timelineStartedAt: planLog.timelineStartedAt ?? execLog.timelineStartedAt,
    steps: [...prefixSteps, ...execLog.steps],
    totalMs: Math.max(0, planLog.totalMs) + Math.max(0, execLog.totalMs),
    ...(pausedMs > 0 ? { pausedMs } : {}),
    ...(waitingMs > 0 ? { waitingMs } : {}),
    ...(combinedTraces ? { traces: combinedTraces } : {})
  };
}
