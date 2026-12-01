export const SOURCE_CHANGED_TASK_STOPPED = "来源数据已变化，本次任务已停止。";

/** A negative-only notification. This protocol cannot resume or write. */
export interface PlanningSourceInvalidationRequest {
  turnId: string;
  hostId: "excel-office" | "wps-et";
  expectedRevision: number;
  workbookIdentity: string;
  authorizedSheetNames: string[];
  checkpointSourceFingerprint: string;
  checkpointKey: string;
  sourceVerification: "verified" | "failed";
  sourceFingerprint: string | null;
}

export interface PlanningSourceInvalidationResult {
  turnId: string;
  status: "waiting_user" | "failed";
  revision: number;
  invalidated: boolean;
  code: "SOURCE_CHANGED" | "SOURCE_UNCHANGED" | "PLANNING_CONTEXT_EVIDENCE_UNREADABLE";
  message: string;
  retryable: boolean;
}

export function assertPlanningSourceInvalidationResult(value: unknown, turnId: string): asserts value is PlanningSourceInvalidationResult {
  const v = value as PlanningSourceInvalidationResult | null;
  if (!v || v.turnId !== turnId || !Number.isInteger(v.revision) || v.revision < 1 ||
      Object.keys(v).some(key => !["turnId", "status", "revision", "invalidated", "code", "message", "retryable"].includes(key)) ||
      typeof v.message !== "string" || typeof v.retryable !== "boolean" ||
      (v.invalidated === true ? (v.status !== "failed" || v.code !== "SOURCE_CHANGED" || v.retryable) :
        (v.invalidated !== false || v.status !== "waiting_user" || !v.retryable ||
          !["SOURCE_UNCHANGED", "PLANNING_CONTEXT_EVIDENCE_UNREADABLE"].includes(v.code)))) {
    throw new Error("原任务失效回执不匹配，尚未确认停止状态。");
  }
}
