/**
 * 运行中「补充（Queued Supplement）」的纯状态机（Excel / WPS 双端共用）。
 *
 * 设计与安全边界：
 * 1. 运行中输入文字按「补充」时，**不打断**当前在途任务，而是收进本机内存待补充项；
 *    多次补充自动合并为同一条，支持一键取回输入框编辑（或按 ↑ 键）与一键撤回。
 * 2. 前序任务结束后的自动派发严守项目安全边界：
 *    - 对话切换或工作簿/授权范围变化 → 挂起（`hold_scope_changed`），绝不跨工作簿/跨范围盲发；
 *    - 写入完成进入「待审阅（确认/放弃）」→ 挂起（`hold_for_review`），绝不绕过写入审阅擅自跑下一轮，
 *      待用户点击「确认变更」结清审阅后再放行；
 *    - 进入「待回答澄清」或「恢复待核对」→ 挂起（`hold_blocked`）；
 *    - 用户主动点击 `■` 停止当前任务，或任务报错停止 → 不自动盲发（保留待补充供用户编辑或手动发）。
 */

export interface QueuedSupplement {
  /** 待补充的文本内容（已 trim）。 */
  text: string;
  /** 入列时所属的会话 id。 */
  conversationId: string;
  /** 入列时的范围模式签名（如 `workbook:selected`）。 */
  scopeSignature: string;
  /** 入列时已核实的授权目标快照（由各端传入后用既有 `checkAuthorizedTarget` 复核）。 */
  createdAt: number;
}

/**
 * 将新输入的补充文本并入当前待补充项（若已有则以中文分号合并，不叠多层占高度）。
 */
export function enqueueSupplement(
  existing: QueuedSupplement | null | undefined,
  next: {
    text: string;
    conversationId: string;
    scopeSignature: string;
    now?: number;
  }
): QueuedSupplement | null {
  const clean = next.text.trim();
  if (!clean) return existing ?? null;
  const now = next.now ?? Date.now();
  if (
    existing &&
    existing.conversationId === next.conversationId &&
    existing.scopeSignature === next.scopeSignature
  ) {
    return {
      ...existing,
      text: `${existing.text}；${clean}`
    };
  }
  return {
    text: clean,
    conversationId: next.conversationId,
    scopeSignature: next.scopeSignature,
    createdAt: now
  };
}

/**
 * 点「编辑」或在空输入框按 `↑` 键时，将待补充内容取回输入框草稿。
 */
export function pullSupplementIntoDraft(
  queued: QueuedSupplement | null | undefined,
  currentDraft: string
): { nextDraft: string; nextQueued: null } | null {
  if (!queued) return null;
  const trimmedDraft = currentDraft.trim();
  return {
    nextDraft: trimmedDraft ? `${queued.text}；${trimmedDraft}` : queued.text,
    nextQueued: null
  };
}

export type QueuedSupplementDecision =
  | { action: "none" }
  | { action: "wait" }
  | { action: "dispatch"; text: string }
  | { action: "hold_for_review"; hint: string }
  | { action: "hold_scope_changed"; hint: string }
  | { action: "hold_blocked"; hint: string };

/**
 * 决定此刻待补充项应该继续等待、自动派发，还是因安全边界挂起等待用户先处置。
 */
export function decideQueuedSupplementDispatch(input: {
  queued: QueuedSupplement | null | undefined;
  taskRunning: boolean;
  currentConversationId: string;
  currentScopeSignature: string;
  /** 宿主目标身份复核是否仍为 `same`。 */
  targetSame: boolean;
  /** 是否有待用户确认/放弃的写入审阅。 */
  awaitingReview: boolean;
  /** 是否有待回答的澄清题。 */
  awaitingClarification: boolean;
  /** 是否有待核对/恢复的断点任务。 */
  awaitingRecovery: boolean;
  /** 上一轮是否因用户主动点击 `■` 停止或异常失败而结束。 */
  lastTurnStoppedOrFailed?: boolean;
}): QueuedSupplementDecision {
  const queued = input.queued;
  if (!queued || !queued.text.trim()) {
    return { action: "none" };
  }
  if (input.taskRunning) {
    return { action: "wait" };
  }
  if (
    queued.conversationId !== input.currentConversationId ||
    queued.scopeSignature !== input.currentScopeSignature ||
    !input.targetSame
  ) {
    return {
      action: "hold_scope_changed",
      hint: "工作簿或授权范围已变化，请核对后编辑发送"
    };
  }
  if (input.awaitingReview) {
    return {
      action: "hold_for_review",
      hint: "确认上方变更后自动继续执行"
    };
  }
  if (input.awaitingClarification || input.awaitingRecovery) {
    return {
      action: "hold_blocked",
      hint: "请先完成上方待确认事项"
    };
  }
  if (input.lastTurnStoppedOrFailed) {
    return {
      action: "hold_blocked",
      hint: "上一步已停止，可点编辑修改或直接发送"
    };
  }
  return {
    action: "dispatch",
    text: queued.text
  };
}
