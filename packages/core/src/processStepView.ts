/**
 * 执行过程（In-Progress & Settled）的三级信息密度判据 —— Excel / WPS 共用纯函数。
 *
 * 设计哲学：
 * - L0 焦点行：区分「只读分析期（analyzing）」与「工作簿备份/写入/回读期（writing）」双色呼吸语义，
 *   并在存在确定性步数进度时提供 2px 线性进度丝的数据源；
 * - L1 左导轨树：每步一行，只露业务动作、目标位置与核心结果事实；
 * - L2 二级审计：工具标识、动作类型、详细文本与纠偏依据（trace）在正常步骤中折叠，
 *   但在失败/告警步骤中**强制默认展开**，确保异常现场零遮蔽。
 */

import { isTerminalStatus } from "./activityTimeline";
import { latestThinkingFocusLine, type ThinkingStreamArtifact } from "./thinkingStreamArtifact";

export type ProcessLiveTone = "analyzing" | "writing";

export interface ProcessStepLike {
  id?: string;
  label: string;
  phase?: string;
  status?: string;
  toolName?: string | null;
  actionType?: string | null;
  note?: string | null;
  detail?: string | null;
  current?: number | null;
  total?: number | null;
  unit?: string | null;
  facts?: readonly { label: string; value: string; style?: "text" | "code" }[] | null;
  trace?: {
    id?: string;
    kind?: string;
    summary?: string;
    basis?: string | null;
    changedFrom?: string | null;
  } | null;
}

export interface DeterminateProcessProgress {
  current: number;
  total: number;
  ratio: number;
  unit: string | null;
}

const WRITE_PHASES: ReadonlySet<string> = new Set([
  "backup",
  "executing",
  "saving",
  "verifying"
]);

/**
 * 运行中脉冲圆点的色彩语义：
 * - `writing`：当前活跃步（若全部已收尾则看最后一步）处于备份、写入、保存或回读验证阶段；
 * - `analyzing`：理解、规划、只读查询或字段检查阶段（尚未触碰工作簿写入）。
 */
export function liveProcessActivityTone(
  steps: readonly Pick<ProcessStepLike, "phase" | "status">[]
): ProcessLiveTone {
  if (steps.length === 0) return "analyzing";
  const active = [...steps].reverse().find((step) => !isTerminalStatus(step.status));
  const focus = active ?? steps[steps.length - 1];
  return focus?.phase && WRITE_PHASES.has(focus.phase) ? "writing" : "analyzing";
}

/**
 * 提取当前正在执行的确定性进度（用于 L0 焦点行下方的 2px 线性进度丝）。
 * 没有明确分母或分母 <= 0 时返回 `null`，绝不伪造百分比。
 */
export function liveDeterminateProgress(
  steps: readonly Pick<ProcessStepLike, "status" | "current" | "total" | "unit">[]
): DeterminateProcessProgress | null {
  const active = [...steps].reverse().find(
    (step) =>
      !isTerminalStatus(step.status) &&
      typeof step.total === "number" &&
      Number.isFinite(step.total) &&
      step.total > 0
  );
  if (!active || active.total == null) return null;
  const current = Math.max(
    0,
    Math.min(active.total, typeof active.current === "number" && Number.isFinite(active.current) ? active.current : 0)
  );
  return {
    current,
    total: active.total,
    ratio: current / active.total,
    unit: active.unit ?? null
  };
}

/**
 * 判断某一步是否携带 L2 技术审计材料（工具名、动作类型、详细诊断、纠偏依据）。
 */
export function stepHasAuditDetails(
  step: Pick<ProcessStepLike, "toolName" | "actionType" | "detail" | "trace">
): boolean {
  return Boolean(step.toolName || step.actionType || step.detail || step.trace);
}

/**
 * L2 审计材料是否默认展开：
 * - `failed` 与真实执行 `warning`（不含用户主动暂停产生的 `segmentStopped`）强制默认展开；
 * - 正常进行中与正常完成的步骤默认收起（运行中由 `.is-live-quiet` 隐藏 `依据` 折叠壳，核心工具/目标/判断直接走 L1 行内展示）。
 */
export function shouldAutoExpandStepAudit(
  status?: string | null,
  options?: { segmentStopped?: boolean }
): boolean {
  if (status === "failed") return true;
  if (status === "warning" && !options?.segmentStopped) return true;
  return false;
}

export interface ScopeSchemaBrief {
  name: string;
  rowCount?: number;
  headers?: readonly unknown[];
}

/**
 * 将已授权工作表的表头元数据浓缩为单行可读摘要（不含任何原始数据行），供「读取已授权表结构」步骤行内展示。
 */
export function summarizeScopeSchemaNote(sheets: readonly ScopeSchemaBrief[]): string | undefined {
  if (!sheets || sheets.length === 0) return undefined;
  const first = sheets[0];
  const headers = (first.headers ?? [])
    .map((h) => (h == null ? "" : String(h).trim()))
    .filter((h) => h.length > 0);
  const headerPart =
    headers.length > 0
      ? `字段：${headers.slice(0, 4).join("、")}${headers.length > 4 ? ` 等 ${headers.length} 列` : ""}`
      : "空表或无表头";
  if (sheets.length === 1) {
    const rowPart =
      typeof first.rowCount === "number" && first.rowCount > 0
        ? `${first.rowCount.toLocaleString()} 行 · `
        : "";
    return `已识别「${first.name}」（${rowPart}${headerPart}）`;
  }
  return `已识别「${first.name}」等 ${sheets.length} 张表（首表${headerPart}）`;
}

/**
 * 运行期过程流的视觉密度模式（仿 Antigravity 双层分级）：
 * - `"lightweight"`：单步初始阶段且无 Python 工件、无思考流、无异常时，采用无外框单行旋转环 + 流光焦点，不弹大卡片；
 * - `"checklist"`：进入第 2 步起、或携带 Python 代码工件 / 实时思考流、或出现告警/失败时，切换为垂直步骤清单 + 底部流光焦点栏。
 */
export type ProcessStreamVisualMode = "lightweight" | "checklist";

export function liveStreamVisualMode(
  steps: readonly Pick<ProcessStepLike, "status">[],
  hasPythonCode = false,
  hasThinking = false
): ProcessStreamVisualMode {
  if (hasPythonCode || hasThinking || steps.length !== 1) return "checklist";
  const only = steps[0];
  if (only.status === "failed" || only.status === "warning") return "checklist";
  return "lightweight";
}

const BOILERPLATE_STEP_NOTES = [
  "先判断是否需要工作簿上下文；尚未读取字段或数据。",
  "先理解当前消息，判断是否需要工作簿上下文；尚未读取字段或数据。",
  "只读取字段结构，不向意图模型发送原始数据行。",
  "已读取表头，不含原始数据行。",
  "已理解并直接回复；未读取工作表"
];

/**
 * 识别系统固定附带的套话说明，避免在里程碑清单的每一步下方重复占行。
 */
export function isBoilerplateStepNote(text?: string | null): boolean {
  const clean = text?.trim() ?? "";
  if (!clean) return true;
  return BOILERPLATE_STEP_NOTES.some((phrase) => clean === phrase || clean.endsWith(phrase));
}

const PYTHON_FOCUS_BY_STAGE: Readonly<Record<string, string>> = {
  generating: "正在生成 Python 分析代码…",
  generated: "Python 分析代码已就绪，准备进入校验…",
  validating: "正在校验 Python 分析代码与沙箱边界…",
  running: "正在无网络隔离沙箱内执行 Python 分析…",
  summarizing: "正在整理沙箱分析结果…"
};

function unitSuffix(unit?: string | null): string {
  if (unit === "rows") return "行";
  if (unit === "fields") return "个字段";
  if (unit === "actions") return "步";
  if (unit === "sheets") return "张表";
  if (unit === "files") return "个文件";
  if (unit === "checks") return "项检查";
  return "";
}

/**
 * 推导底部 `✦` 流光实时焦点短句（仿 Antigravity `update_focus`）：
 * 优先呈现活跃 Python 沙箱阶段，其次取当前活跃步骤的非套话进度说明或标题。
 */
export function liveFocusSummary(
  steps: readonly (ProcessStepLike & {
    pythonCode?: { stage?: string | null } | null;
    thinking?: ThinkingStreamArtifact | null;
  })[]
): string | null {
  if (steps.length === 0) return null;
  const active = [...steps].reverse().find((step) => !isTerminalStatus(step.status));
  const target = active ?? steps[steps.length - 1];
  if (!target) return null;

  const pyStage = target.pythonCode?.stage ?? null;
  if (pyStage && pyStage in PYTHON_FOCUS_BY_STAGE) {
    return PYTHON_FOCUS_BY_STAGE[pyStage];
  }

  if (target.thinking?.stage === "streaming") {
    const thinkingLine = latestThinkingFocusLine(target.thinking, 50);
    if (thinkingLine) {
      return `正在思考：${thinkingLine}`;
    }
  }

  const candidateNote = !isBoilerplateStepNote(target.note)
    ? target.note!.trim()
    : !isBoilerplateStepNote(target.detail)
      ? target.detail!.trim()
      : "";

  const progressPart =
    typeof target.total === "number" && target.total > 0
      ? `（${target.current ?? 0} / ${target.total} ${unitSuffix(target.unit)}）`.replace(/\s+）$/, "）")
      : "";

  if (candidateNote) {
    const oneLine = candidateNote.split(/\r?\n/)[0].trim();
    const clipped = oneLine.length > 56 ? `${oneLine.slice(0, 55)}…` : oneLine;
    return `${clipped}${progressPart}`;
  }

  const baseLabel = target.label.trim();
  if (!baseLabel) return null;
  const suffix = baseLabel.endsWith("…") || baseLabel.endsWith("...") ? "" : "…";
  return `${baseLabel}${progressPart}${suffix}`;
}
