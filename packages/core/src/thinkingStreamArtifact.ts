/**
 * 模型实时思考流工件（Thinking Stream Artifact）—— Excel / WPS 共用纯逻辑层。
 *
 * 设计边界：
 * 1. 按 `(streamId, version)` 单调归并增量片段，防 SSE 重放或乱序导致文本重复拼接；
 * 2. 思考文本属于运行期易失展示材料（服务端落盘前剥离 `delta` / `text` 并置 `textRetained = false`），
 *    重连/历史恢复只拿到状态与字符数时，如实提示未保留正文；
 * 3. 运行中当前活跃步骤默认展开 4~5 行微视窗（`peek`），步骤收尾或进入下一步后自动收拢为单行芯片（`chip`），
 *    用户手动点开/收起的选择优先于自动规则。
 */

export type ThinkingStreamStage = "streaming" | "completed";

export interface ThinkingStreamLimits {
  maxCharsPerEvent: number;
  maxTotalChars: number;
  previewLines: number;
}

export const DEFAULT_THINKING_STREAM_LIMITS: ThinkingStreamLimits = {
  maxCharsPerEvent: 4000,
  maxTotalChars: 12000,
  previewLines: 5
};

export interface ThinkingStreamEvent {
  streamId: string;
  stage: ThinkingStreamStage;
  version?: number;
  delta?: string;
  text?: string;
  chars?: number;
  textRetained?: boolean;
  truncated?: boolean;
}

export interface ThinkingStreamArtifact {
  streamId: string;
  stage: ThinkingStreamStage;
  version: number;
  text: string;
  chars: number;
  textRetained: boolean;
  truncated: boolean;
}

export const THINKING_STREAM_UNAVAILABLE_NOTE =
  "思考过程仅在当次运行期间实时展示，未写入持久化账本。";

export function applyThinkingStreamEvent(
  current: ThinkingStreamArtifact | null,
  event: ThinkingStreamEvent,
  limits: ThinkingStreamLimits = DEFAULT_THINKING_STREAM_LIMITS
): ThinkingStreamArtifact {
  const version =
    typeof event.version === "number" && Number.isFinite(event.version)
      ? Math.max(1, Math.floor(event.version))
      : 1;

  // 新的思考流 ID：开启新工件
  if (!current || current.streamId !== event.streamId) {
    const rawText =
      typeof event.text === "string"
        ? event.text
        : typeof event.delta === "string"
          ? event.delta
          : "";
    const clipped =
      rawText.length > limits.maxTotalChars
        ? rawText.slice(0, limits.maxTotalChars)
        : rawText;
    const truncated = Boolean(event.truncated) || clipped.length < rawText.length;
    const chars =
      typeof event.chars === "number" && event.chars >= 0
        ? Math.max(clipped.length, Math.floor(event.chars))
        : clipped.length;
    return {
      streamId: event.streamId,
      stage: event.stage,
      version,
      text: clipped,
      chars,
      textRetained: clipped.length > 0 || event.textRetained !== false,
      truncated
    };
  }

  // 同一 streamId 下忽略重放或过期帧
  if (version <= current.version) {
    return current;
  }

  let nextText = current.text;
  let overflowed = false;
  if (typeof event.text === "string") {
    nextText =
      event.text.length > limits.maxTotalChars
        ? event.text.slice(0, limits.maxTotalChars)
        : event.text;
    overflowed = nextText.length < event.text.length;
  } else if (typeof event.delta === "string" && event.delta.length > 0) {
    const remaining = Math.max(0, limits.maxTotalChars - current.text.length);
    const piece = event.delta.slice(0, remaining);
    nextText = current.text + piece;
    overflowed = piece.length < event.delta.length;
  }

  const chars =
    typeof event.chars === "number" && event.chars >= 0
      ? Math.max(nextText.length, Math.floor(event.chars))
      : Math.max(current.chars, nextText.length);

  return {
    streamId: current.streamId,
    stage: current.stage === "completed" ? "completed" : event.stage,
    version,
    text: nextText,
    chars,
    textRetained: nextText.length > 0 || (current.textRetained && event.textRetained !== false),
    truncated: current.truncated || Boolean(event.truncated) || overflowed
  };
}

export type InlineThinkingDisplayMode = "none" | "peek" | "chip";

export function stepInlineThinkingDisplay(input: {
  artifact?: ThinkingStreamArtifact | null;
  isCurrentStep: boolean;
  hasLaterStep: boolean;
  live: boolean;
  userExpanded: boolean | null;
}): InlineThinkingDisplayMode {
  const { artifact, isCurrentStep, hasLaterStep, live, userExpanded } = input;
  if (!artifact || (artifact.text.trim().length === 0 && artifact.chars <= 0)) {
    return "none";
  }
  if (userExpanded === true) return "peek";
  if (userExpanded === false) return "chip";
  // 运行中且处于当前最新活跃步骤时默认展开 4~5 行思考微视窗；一旦进入下一步或本轮结束，自动收拢成单行芯片
  if (live && isCurrentStep && !hasLaterStep && artifact.text.trim().length > 0) {
    return "peek";
  }
  return "chip";
}

export function latestThinkingStream<
  T extends { thinking?: ThinkingStreamArtifact | null }
>(steps: readonly T[]): ThinkingStreamArtifact | null {
  for (let i = steps.length - 1; i >= 0; i -= 1) {
    const candidate = steps[i].thinking;
    if (candidate && (candidate.text.trim().length > 0 || candidate.chars > 0)) {
      return candidate;
    }
  }
  return null;
}

export function latestThinkingFocusLine(
  artifact?: ThinkingStreamArtifact | null,
  maxChars = 54
): string | null {
  if (!artifact || !artifact.text.trim()) return null;
  const lines = artifact.text
    .split(/\r?\n/)
    .map((line) => line.replace(/^[#>*\-\d.\s]+/, "").trim())
    .filter(Boolean);
  if (lines.length === 0) return null;
  const tail = lines[lines.length - 1];
  return tail.length > maxChars ? `${tail.slice(0, maxChars - 1)}…` : tail;
}
