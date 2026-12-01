import { timelineDurations, isTerminalStatus } from "@excel-bro/core/activityTimeline";
import {
  foldedProcessLine,
  isCompactMessageProcess,
  processPanelBodyMaxHeight,
  processPanelExpanded,
  processPanelHasOverflow,
  type ProcessPanelUserChoice
} from "@excel-bro/core/processPanel";
import {
  isBoilerplateStepNote,
  liveDeterminateProgress,
  liveFocusSummary,
  liveProcessActivityTone,
  liveStreamVisualMode,
  shouldAutoExpandStepAudit,
  stepHasAuditDetails
} from "@excel-bro/core/processStepView";
import {
  latestPythonCode,
  pythonCodeLineCount,
  stepInlinePythonDisplay
} from "@excel-bro/core/pythonCodeArtifact";
import {
  latestThinkingStream,
  stepInlineThinkingDisplay
} from "@excel-bro/core/thinkingStreamArtifact";
import {
  followingAfterScroll,
  isNearScrollBottom,
  scrollJumpLabel,
  shouldFollowAfterLayout
} from "@excel-bro/core/scrollFollow";
import { useEffect, useId, useLayoutEffect, useRef, useState } from "react";
import { PrePlanningPauseCard } from "./PrePlanningPauseCard";
import PythonCodeBlock from "./PythonCodeBlock";
import ThinkingStreamBlock from "./ThinkingStreamBlock";
import { PYTHON_CODE_LIMITS, THINKING_STREAM_LIMITS } from "../contracts";
import type {
  TaskProgressPhase,
  TaskProgressStatus,
  TaskProgressTarget
} from "../contracts";
import type {
  ActivityLog,
  ActivityOutcome,
  ActivityStep
} from "../hooks/useActivityProgress";

/**
 * 这一段回复在对话里的位置信息。
 *
 * 它**只是展示**：续跑段不重排编号，历史段提供"查看后续进展"的定位入口。
 * 任务身份、步骤身份、事件序号与写入回执都不经过这里。
 */
export interface ActivitySegmentView {
  /** 这一段是接着原任务继续的（不显示"步骤 1"这种重排编号）。 */
  continuesTask?: boolean;
  /** 这一段已被后续回复接续：给出轻量定位入口。 */
  onShowLater?: () => void;
  /** 定位入口的文案，例如「查看后续进展」。 */
  laterLabel?: string;
  /** 这一段是当前活动的展示位置。 */
  live?: boolean;
}

interface TaskProgressTimelineProps {
  log: ActivityLog;
  live?: boolean;
  onStop?: () => void;
  onCancel?: () => void;
  onCancelPaused?: () => void;
  onRetry?: () => void;
  retryDisabled?: boolean;
  onContinue?: () => void;
  continueBusy?: boolean;
  continuationError?: string;
  segment?: ActivitySegmentView;
  /**
   * 这一段正在等用户回答澄清问题。
   */
  awaitingAnswer?: boolean;
}

const PHASE_LABELS: Record<TaskProgressPhase, string> = {
  intent: "理解",
  planning: "规划",
  preflight: "检查",
  backup: "备份",
  executing: "执行",
  saving: "保存",
  verifying: "验证",
  refreshing: "刷新"
};

const STATUS_LABELS: Record<TaskProgressStatus, string> = {
  started: "正在处理",
  progress: "进行中",
  completed: "已完成",
  warning: "需要注意",
  failed: "执行失败",
  cancelled: "已取消"
};

const OUTCOME_LABELS: Record<ActivityOutcome, string> = {
  completed: "已完成",
  awaiting_input: "等待下一步操作",
  warning: "需要注意",
  failed: "执行失败",
  cancelled: "已取消",
  interrupted: "连接中断"
};

const STATUS_ICONS: Record<TaskProgressStatus, string> = {
  started: "●",
  progress: "●",
  completed: "✓",
  warning: "!",
  failed: "×",
  cancelled: "■"
};

function formatElapsed(ms: number): string {
  if (ms < 1000) return Math.max(0, Math.round(ms)) + "ms";
  return (ms / 1000).toFixed(1) + "s";
}

function formatLiveElapsed(ms: number): string {
  const clamped = Math.max(100, Math.round(ms));
  if (clamped < 60_000) return (clamped / 1000).toFixed(1) + "s";
  const minutes = Math.floor(clamped / 60_000);
  const seconds = Math.round((clamped % 60_000) / 1000);
  return seconds > 0 ? `${minutes}分${seconds}秒` : `${minutes}分`;
}

function unitLabel(step: ActivityStep): string {
  if (step.unit === "rows") return "行";
  if (step.unit === "fields") return "个字段";
  if (step.unit === "actions") return "步";
  if (step.unit === "sheets") return "张表";
  if (step.unit === "files") return "个文件";
  if (step.unit === "checks") return "项检查";
  return "";
}

function formatTarget(target?: TaskProgressTarget | null): string {
  if (!target) return "";
  const workbook = target.file?.trim() ?? "";
  const sheet = target.sheet?.trim() ?? "";
  const range = target.range?.trim() ?? "";
  let location = workbook;
  if (sheet) location += (location ? " › " : "") + sheet;
  if (range) location += (location ? "!" : "") + range;
  return location;
}

function stepStatus(step: ActivityStep): TaskProgressStatus {
  return step.status ?? "completed";
}

function scrollableAncestor(from: HTMLElement | null): HTMLElement | null {
  let node = from?.parentElement ?? null;
  while (node) {
    const overflowY = window.getComputedStyle?.(node).overflowY;
    if (overflowY === "auto" || overflowY === "scroll") return node;
    node = node.parentElement;
  }
  return null;
}

export function TaskProgressTimeline({
  log,
  live = false,
  onStop,
  onCancel,
  onCancelPaused,
  onRetry,
  retryDisabled = false,
  onContinue,
  continueBusy = false,
  continuationError,
  segment,
  awaitingAnswer = false
}: TaskProgressTimelineProps) {
  const [clock, setClock] = useState(Date.now);
  useEffect(() => {
    if (!live) return;
    setClock(Date.now());
    const timer = window.setInterval(() => setClock(Date.now()), 200);
    return () => window.clearInterval(timer);
  }, [live]);

  const origin = log.timelineStartedAt ?? clock - log.totalMs;
  const durations = timelineDurations(
    log,
    origin,
    log.timelineStartedAt !== undefined && live ? clock : origin + log.totalMs
  );

  const [userChoice, setUserChoice] = useState<ProcessPanelUserChoice>(null);
  const expanded = processPanelExpanded({
    live,
    outcome: log.outcome ?? null,
    userChoice,
    awaitingAnswer
  });

  const [enlarged, setEnlarged] = useState(false);
  const bodyCap = processPanelBodyMaxHeight({ live, enlarged });
  const [hasLongContent, setHasLongContent] = useState(false);

  // Per-step manual toggle for Python, Thinking, and single-line step detail inspection.
  const [stepCodeOpenMap, setStepCodeOpenMap] = useState<Record<string, boolean>>({});
  const [settledCodeOpen, setSettledCodeOpen] = useState(false);
  const [stepThinkingOpenMap, setStepThinkingOpenMap] = useState<Record<string, boolean>>({});
  const [settledThinkingOpen, setSettledThinkingOpen] = useState(false);
  const [openStepKey, setOpenStepKey] = useState<string | null>(null);

  useEffect(() => {
    if (live || expanded) {
      setSettledCodeOpen(false);
      setSettledThinkingOpen(false);
    }
  }, [live, expanded]);

  const contentId = useId();
  const sectionRef = useRef<HTMLElement>(null);
  const contentBodyRef = useRef<HTMLDivElement>(null);
  const headerToggleRef = useRef<HTMLButtonElement>(null);
  const innerFollowingRef = useRef(true);
  const [awayFromInnerBottom, setAwayFromInnerBottom] = useState(false);
  const pendingAnchorRef = useRef<{ bottom: number; scroller: HTMLElement | null } | null>(null);

  const visibleTraceIds = new Set(
    log.steps
      .map((step) => step.trace?.id)
      .filter((id): id is string => Boolean(id))
  );
  const unmatchedTraces = (log.traces ?? []).filter(
    (trace) => !visibleTraceIds.has(trace.id)
  );
  const lastStep = log.steps.length > 0 ? log.steps[log.steps.length - 1] : undefined;
  const activeStep = [...log.steps].reverse().find((step) => !isTerminalStatus(step.status));
  const overallStatus: ActivityOutcome | TaskProgressStatus =
    log.outcome ?? (live ? "progress" : lastStep ? stepStatus(lastStep) : "progress");
  const overallLabel =
    awaitingAnswer
      ? "等待你的回答"
      : !live && segment?.onShowLater
        ? "本段已结束 · 已接续"
        : !live &&
            log.outcome === "awaiting_input" &&
            log.steps.some((step) => step.id === "preflight-plan" && step.status === "completed")
          ? "预览已生成 · 待确认写入"
          : continueBusy && onContinue
            ? "正在继续"
            : onContinue
              ? "已暂停"
              : log.outcome != null
                ? OUTCOME_LABELS[log.outcome]
                : STATUS_LABELS[overallStatus as TaskProgressStatus];
  const processLabel =
    segment?.continuesTask
      ? "接续过程"
      : log.outcome === "awaiting_input"
        ? "需求分析过程"
        : "执行过程";

  const pythonCode = latestPythonCode(log.steps);
  const anyStepOwnsPython = log.steps.some((step) => Boolean(step.pythonCode));
  const latestThinking = latestThinkingStream(log.steps);
  const streamMode = live
    ? liveStreamVisualMode(log.steps, Boolean(pythonCode), Boolean(latestThinking))
    : "checklist";
  const focusText = live && streamMode === "checklist" ? liveFocusSummary(log.steps) : null;
  const controlsInFocusBar = Boolean(live && expanded && focusText && (onStop || onCancel));

  const activeStepOrdinal = (() => {
    const activeIdx = log.steps.findIndex((step) => !isTerminalStatus(step.status));
    return activeIdx >= 0 ? activeIdx + 1 : log.steps.length;
  })();

  const headingText = expanded
    ? live
      ? `步骤 ${activeStepOrdinal} / ${log.steps.length} · ${formatLiveElapsed(durations.activeMs)}`
      : `${processLabel} · ${log.steps.length} 步 · ${formatElapsed(durations.activeMs)}`
    : foldedProcessLine({
        conclusion: live && !onContinue && activeStep ? `${activeStep.label}…` : overallLabel,
        activeMs: durations.activeMs
      });

  const settledPythonLines = pythonCodeLineCount(pythonCode);
  const inlinePeekLimits = {
    ...PYTHON_CODE_LIMITS,
    collapseAfterLines: PYTHON_CODE_LIMITS.previewLines
  };

  useLayoutEffect(() => {
    if (!expanded) {
      setHasLongContent(false);
      return;
    }
    const body = contentBodyRef.current;
    if (!body) return;
    const measure = () => {
      setHasLongContent(
        processPanelHasOverflow({ live, enlarged, contentHeight: body.scrollHeight })
      );
    };
    measure();
    if (typeof ResizeObserver === "undefined") return;
    const observer = new ResizeObserver(measure);
    observer.observe(body);
    return () => observer.disconnect();
  }, [expanded, live, enlarged, log.steps.length, unmatchedTraces.length]);

  useLayoutEffect(() => {
    const body = contentBodyRef.current;
    if (!body || !expanded) return;
    if (shouldFollowAfterLayout({ following: innerFollowingRef.current, metrics: body })) {
      body.scrollTop = body.scrollHeight;
      setAwayFromInnerBottom(false);
    }
  }, [expanded, log.steps.length]);

  useLayoutEffect(() => {
    const pending = pendingAnchorRef.current;
    pendingAnchorRef.current = null;
    const section = sectionRef.current;
    const scroller = pending?.scroller ?? null;
    if (!pending || !section || !scroller) return;
    if (isNearScrollBottom(scroller)) return;
    const delta = section.getBoundingClientRect().bottom - pending.bottom;
    if (Math.abs(delta) < 1) return;
    scroller.scrollTop += delta;
  }, [expanded]);

  const applyExpanded = (next: boolean) => {
    const section = sectionRef.current;
    pendingAnchorRef.current = section
      ? { bottom: section.getBoundingClientRect().bottom, scroller: scrollableAncestor(section) }
      : null;
    setUserChoice(next ? "expanded" : "collapsed");
  };

  const collapseFromBottom = () => {
    applyExpanded(false);
    const returnToHeader = () => {
      headerToggleRef.current?.focus({ preventScroll: true });
    };
    if (typeof window.requestAnimationFrame === "function") {
      window.requestAnimationFrame(returnToHeader);
    } else {
      window.setTimeout(returnToHeader, 0);
    }
  };

  const handleInnerScroll = () => {
    const body = contentBodyRef.current;
    if (!body) return;
    const following = followingAfterScroll(body);
    innerFollowingRef.current = following;
    setAwayFromInnerBottom(!following);
  };

  const scrollInnerToLatest = () => {
    const body = contentBodyRef.current;
    if (!body) return;
    innerFollowingRef.current = true;
    body.scrollTop = body.scrollHeight;
    setAwayFromInnerBottom(false);
  };

  const innerJump = scrollJumpLabel({ running: live, scope: "process" });
  const liveTone = live ? liveProcessActivityTone(log.steps) : undefined;
  const liveProgress = live ? liveDeterminateProgress(log.steps) : null;
  const hideVisualOverallBadge = Boolean(
    (live && !onContinue && !awaitingAnswer) ||
    (!live && !expanded && (log.outcome === "completed" || log.outcome === "cancelled"))
  );

  return (
    <section
      ref={sectionRef}
      className={
        "task-progress-timeline " +
        (live ? "activity-card is-live" : "activity-log-card")
      }
      data-status={overallStatus}
      data-live-tone={liveTone}
      data-stream-mode={streamMode}
      data-expanded={expanded ? "true" : "false"}
      data-folded={expanded ? "false" : "true"}
      aria-live={live ? "polite" : undefined}
    >
      <div className="task-progress-header">
        <div
          className={
            "task-progress-heading" +
            (!live && !expanded ? " is-clickable-trace" : "")
          }
          onClick={!live && !expanded ? () => applyExpanded(true) : undefined}
        >
          {live ? (
            <span className="activity-pulse" data-tone={liveTone} aria-hidden="true">
              <i />
            </span>
          ) : (
            <span className="task-progress-chevron" aria-hidden="true">
              {expanded ? "▾" : "▸"}
            </span>
          )}
          <strong title="本段实际用时；阶段与工具可能重叠，步骤耗时不能相加。">
            {headingText}
          </strong>
          {!live && !expanded && log.outcome === "completed" && log.steps.length > 1 && (
            <span className="task-progress-step-count">
              · {log.steps.length} 个步骤
            </span>
          )}
          {log.outcome !== "cancelled" &&
            (durations.pausedMs > 0 || durations.waitingMs >= 1000) && (
            <small
              className="task-progress-duration-breakdown"
              title="本段停止时的计时快照；等待进度仅表示未接收进度的时间，不证明后台正在运行或已暂停。"
            >
              暂停 {formatElapsed(durations.pausedMs)} · 等待进度 {formatElapsed(durations.waitingMs)}
            </small>
          )}
          <span
            className={
              "task-progress-overall" + (hideVisualOverallBadge ? " sr-only" : "")
            }
          >
            {overallLabel}
          </span>
        </div>
        <div className="task-progress-actions">
          {/* 完成收拢态下直接保留极简 `💭 思考过程` 与 `</> Python 代码` 入口 */}
          {!live && !expanded && latestThinking && (
            <button
              type="button"
              className="task-progress-thinking-pill"
              aria-expanded={settledThinkingOpen}
              onClick={() => setSettledThinkingOpen((open) => !open)}
            >
              {"💭 "}
              {settledThinkingOpen
                ? "收起思考"
                : latestThinking.chars > 0
                  ? `思考过程 (${latestThinking.chars}字)`
                  : "思考过程"}
            </button>
          )}
          {!live && !expanded && pythonCode && (
            <button
              type="button"
              className="task-progress-python-pill"
              aria-expanded={settledCodeOpen}
              onClick={() => setSettledCodeOpen((open) => !open)}
            >
              {"</> "}
              {settledCodeOpen
                ? "收起代码"
                : settledPythonLines != null
                  ? `Python 代码 (${settledPythonLines}行)`
                  : "Python 代码"}
            </button>
          )}
          {segment?.onShowLater && (
            <button
              type="button"
              className="task-progress-jump"
              onClick={segment.onShowLater}
            >
              {segment.laterLabel ?? "查看后续进展"} →
            </button>
          )}
          {expanded && awayFromInnerBottom && (
            <button
              type="button"
              className="task-progress-jump"
              aria-label={innerJump.ariaLabel}
              onClick={scrollInnerToLatest}
            >
              {innerJump.text}
            </button>
          )}
          {expanded && (hasLongContent || enlarged) && (
            <button
              type="button"
              className="task-progress-toggle"
              aria-pressed={enlarged}
              onClick={() => setEnlarged((current) => !current)}
            >
              {enlarged ? "还原高度" : "多显示几行"}
            </button>
          )}
          {!live && onRetry && (
            <button
              type="button"
              className="activity-retry-button"
              disabled={retryDisabled}
              onClick={onRetry}
            >
              重试
            </button>
          )}
          {!live && !onContinue && onCancelPaused && (
            <button
              type="button"
              className="analysis-pause-cancel-button"
              disabled={continueBusy}
              onClick={onCancelPaused}
            >
              取消
            </button>
          )}
          {onContinue && (
            <PrePlanningPauseCard
              busy={continueBusy}
              error={continuationError}
              onContinue={onContinue}
              onCancel={onCancelPaused}
            />
          )}
          {!controlsInFocusBar && onStop && (
            <button
              type="button"
              className="activity-stop-button"
              onClick={onStop}
            >
              暂停
            </button>
          )}
          {!controlsInFocusBar && onCancel && (
            <button
              type="button"
              className="activity-cancel-button"
              onClick={onCancel}
            >
              取消
            </button>
          )}
          <button
            ref={headerToggleRef}
            type="button"
            className="task-progress-toggle"
            aria-expanded={expanded}
            aria-controls={contentId}
            aria-label={expanded ? "收起" : "查看过程"}
            onClick={() => applyExpanded(!expanded)}
          >
            {expanded ? "收起" : "查看过程"}
          </button>
        </div>
      </div>

      {/* 完成收拢态下单独点开的左竖线思考过程回看 */}
      {!live && !expanded && settledThinkingOpen && latestThinking && (
        <div className="task-progress-settled-thinking">
          <ThinkingStreamBlock
            artifact={latestThinking}
            open
            previewLines={THINKING_STREAM_LIMITS.previewLines}
            expandedView
            onToggle={() => setSettledThinkingOpen(false)}
          />
        </div>
      )}

      {/* 完成收拢态下单独点开的只读 Python 代码抽屉 */}
      {!live && !expanded && settledCodeOpen && pythonCode && (
        <div className="task-progress-settled-python">
          <PythonCodeBlock
            artifact={pythonCode}
            taskId={log.operationId ?? null}
            limits={PYTHON_CODE_LIMITS}
            defaultExpanded
          />
        </div>
      )}

      {live && liveProgress && (
        <div className="task-progress-hairline" aria-hidden="true" data-tone={liveTone}>
          <i style={{ width: `${Math.round(liveProgress.ratio * 100)}%` }} />
        </div>
      )}

      {expanded && (
        <div id={contentId} className="task-progress-content">
          <div
            ref={contentBodyRef}
            className="task-progress-content-body"
            onScroll={handleInnerScroll}
            tabIndex={0}
            role="group"
            aria-label={`${processLabel}详细步骤`}
            style={{
              ["--process-panel-max-height" as string]: `${bodyCap}px`
            }}
          >
            {log.connectionState &&
              log.connectionState !== "connected" &&
              log.connectionMessage && (
                <div
                  className="task-progress-connection"
                  data-state={log.connectionState}
                >
                  {log.connectionMessage}
                </div>
              )}
            <ol className="activity-steps">
              {log.steps.map((step, index) => {
                const status = stepStatus(step);
                if (!live && !awaitingAnswer && isCompactMessageProcess(log)) {
                  return (
                    <li key={step.id} data-status={status}>
                      <span
                        className="activity-step-check"
                        data-status={status}
                        aria-label={STATUS_LABELS[status]}
                      >
                        {STATUS_ICONS[status]}
                      </span>
                      <div className="activity-step-body">
                        <div className="activity-step-title-row">
                          <strong className="activity-step-label">
                            {step.note || step.label}
                          </strong>
                        </div>
                      </div>
                    </li>
                  );
                }
                const segmentStopped =
                  status === "warning" &&
                  !!step.id &&
                  log.closedByFinish?.includes(step.id) === true;
                const target = formatTarget(step.target);
                const isCurrent =
                  !isTerminalStatus(step.status) &&
                  log.steps.slice(index + 1).every((later) => isTerminalStatus(later.status));
                const hasLaterStep = index < log.steps.length - 1;
                const stepKey = step.id ?? `${step.label}-${index}`;
                const userPythonChoice =
                  stepKey in stepCodeOpenMap ? stepCodeOpenMap[stepKey] : null;
                const pythonMode = stepInlinePythonDisplay({
                  artifact: step.pythonCode,
                  isCurrentStep: isCurrent,
                  hasLaterStep,
                  live,
                  userExpanded: userPythonChoice
                });
                const stepPyLines = pythonCodeLineCount(step.pythonCode);

                const userThinkingChoice =
                  stepKey in stepThinkingOpenMap ? stepThinkingOpenMap[stepKey] : null;
                const thinkingMode = stepInlineThinkingDisplay({
                  artifact: step.thinking,
                  isCurrentStep: isCurrent,
                  hasLaterStep,
                  live,
                  userExpanded: userThinkingChoice
                });

                const meaningfulNote =
                  step.note && !isBoilerplateStepNote(step.note) ? step.note : null;
                const stoppedFallback = segmentStopped
                  ? "本段已停止接收进度，完成情况以后续进展为准。"
                  : null;

                const hasAudit = stepHasAuditDetails(step);
                const autoOpenAudit = shouldAutoExpandStepAudit(status, { segmentStopped });
                const liveInlineTool = live && step.toolName ? step.toolName : null;
                const liveInlineTrace =
                  live &&
                  isCurrent &&
                  step.trace?.summary &&
                  (!meaningfulNote || !meaningfulNote.includes(step.trace.summary))
                    ? `判断：${step.trace.summary}`
                    : null;
                const factsInlineText =
                  step.facts && step.facts.length > 0
                    ? step.facts.map((f) => f.value).join(" · ")
                    : null;
                const rawSingleLineSummary =
                  meaningfulNote ?? liveInlineTrace ?? factsInlineText;
                const duplicatedInFocusBar = Boolean(
                  live &&
                  isCurrent &&
                  focusText &&
                  rawSingleLineSummary &&
                  focusText.includes(
                    rawSingleLineSummary.slice(0, Math.min(10, rawSingleLineSummary.length))
                  )
                );
                const singleLineSummary = duplicatedInFocusBar ? null : rawSingleLineSummary;
                const stepExpandableDetail =
                  step.detail && !isBoilerplateStepNote(step.detail) && step.detail !== singleLineSummary
                    ? step.detail
                    : meaningfulNote && meaningfulNote.length > 26
                      ? meaningfulNote
                      : null;
                const isStepDetailOpen = openStepKey === stepKey && Boolean(stepExpandableDetail);

                const isSpinningStep =
                  !segmentStopped && (status === "started" || status === "progress");
                const liveStepMs =
                  live && isSpinningStep
                    ? typeof step.startedAt === "number"
                      ? Math.max(step.elapsedMs ?? 0, clock - step.startedAt)
                      : step.elapsedMs ?? 0
                    : step.elapsedMs ?? 0;
                const showStepDuration =
                  (live && isSpinningStep) ||
                  (typeof step.elapsedMs === "number" && step.elapsedMs > 0);
                const durationLabel = showStepDuration
                  ? live && isSpinningStep
                    ? formatLiveElapsed(liveStepMs)
                    : formatElapsed(step.elapsedMs!)
                  : null;

                return (
                  <li
                    key={stepKey}
                    data-status={segmentStopped ? "interrupted" : status}
                    data-current={isCurrent ? "true" : undefined}
                  >
                    <span
                      className="activity-step-check"
                      data-status={segmentStopped ? "interrupted" : status}
                      aria-label={segmentStopped ? "本段已中断" : STATUS_LABELS[status]}
                    >
                      {segmentStopped ? (
                        "Ⅱ"
                      ) : isSpinningStep ? (
                        <i className="agy-step-spinner" aria-hidden="true" />
                      ) : (
                        STATUS_ICONS[status]
                      )}
                    </span>
                    <div className="activity-step-body">
                      {/* Antigravity 严格单行步骤行：动作 + 等宽胶囊 + 单行摘要 + 右侧耗时 */}
                      <div
                        className={
                          "activity-step-title-row agy-single-line-row" +
                          (stepExpandableDetail ? " is-expandable" : "")
                        }
                        onClick={
                          stepExpandableDetail
                            ? (event) => {
                                if ((event.target as HTMLElement).closest("button")) return;
                                setOpenStepKey((cur) => (cur === stepKey ? null : stepKey));
                              }
                            : undefined
                        }
                      >
                        <strong
                          className={
                            "activity-step-label" +
                            (live && isCurrent && streamMode === "lightweight"
                              ? " agy-live-shimmer"
                              : "")
                          }
                        >
                          {step.label}
                        </strong>
                        {(liveInlineTool || target) && (
                          <span className="activity-step-inline-facts">
                            {liveInlineTool && (
                              <code className="activity-step-inline-pill" title={liveInlineTool}>
                                {liveInlineTool}
                              </code>
                            )}
                            {target && (
                              <code className="activity-step-inline-target" title={target}>
                                {target}
                              </code>
                            )}
                          </span>
                        )}
                        {singleLineSummary && (
                          <span
                            className="activity-step-note activity-step-inline-summary"
                            title={singleLineSummary}
                          >
                            {singleLineSummary}
                          </span>
                        )}
                        {live && isCurrent && liveInlineTrace && meaningfulNote && (
                          <span className="sr-only">{liveInlineTrace}</span>
                        )}
                        {step.pythonCode && (
                          <button
                            type="button"
                            className="python-step-chip"
                            aria-expanded={pythonMode === "peek"}
                            onClick={() =>
                              setStepCodeOpenMap((prev) => ({
                                ...prev,
                                [stepKey]: pythonMode !== "peek"
                              }))
                            }
                          >
                            {"</> "}
                            {stepPyLines != null ? `${stepPyLines} 行 · ` : ""}
                            {pythonMode === "peek" ? "收起代码" : "查看代码"}
                          </button>
                        )}
                        {durationLabel && (
                          <span
                            className={`activity-step-duration${live && isSpinningStep ? " is-live" : ""}`}
                          >
                            {durationLabel}
                          </span>
                        )}
                      </div>

                      {isStepDetailOpen && stepExpandableDetail && (
                        <p className="activity-step-expanded-detail">
                          {stepExpandableDetail}
                        </p>
                      )}
                      {stoppedFallback && (
                        <p className="activity-step-note">{stoppedFallback}</p>
                      )}
                      {step.total != null && (
                        <div
                          className="activity-measure"
                          role="progressbar"
                          aria-valuemin={0}
                          aria-valuemax={step.total}
                          aria-valuenow={step.current ?? 0}
                        >
                          <span>
                            {step.current ?? 0} / {step.total} {unitLabel(step)}
                          </span>
                          <i
                            style={{
                              width:
                                Math.min(
                                  100,
                                  step.total > 0
                                    ? ((step.current ?? 0) / step.total) * 100
                                    : 0
                                ) + "%"
                            }}
                          />
                        </div>
                      )}
                      {/* Antigravity 左竖线无框思考流：流式时展开，结束后原位收为单行 `▸ 已思考 · N字` */}
                      {step.thinking && thinkingMode !== "none" && (
                        <ThinkingStreamBlock
                          artifact={step.thinking}
                          live={live && isCurrent}
                          open={thinkingMode === "peek"}
                          previewLines={THINKING_STREAM_LIMITS.previewLines}
                          expandedView={!live && userThinkingChoice === true}
                          elapsedLabel={live && isCurrent ? durationLabel : null}
                          onToggle={() =>
                            setStepThinkingOpenMap((prev) => ({
                              ...prev,
                              [stepKey]: thinkingMode !== "peek"
                            }))
                          }
                        />
                      )}
                      {/* 阶段 ① / ②（及主动展开态）：直接在 Python 步骤下内联渲染 6 行深色微视窗 */}
                      {step.pythonCode && pythonMode === "peek" && (
                        <PythonCodeBlock
                          artifact={step.pythonCode}
                          taskId={log.operationId ?? null}
                          limits={inlinePeekLimits}
                        />
                      )}
                      {hasAudit && (
                        <details
                          className={
                            "activity-step-audit" +
                            (live && !autoOpenAudit ? " is-live-quiet" : "")
                          }
                          open={autoOpenAudit}
                        >
                          <summary className="activity-step-audit-trigger">依据</summary>
                          <div className="activity-step-audit-body">
                            {((!liveInlineTool && step.toolName) || step.actionType) && (
                              <div className="activity-step-badges">
                                {step.phase && (
                                  <span className="activity-step-badge is-phase">
                                    {PHASE_LABELS[step.phase]}
                                  </span>
                                )}
                                {!liveInlineTool && step.toolName && (
                                  <span className="activity-step-badge is-technical">
                                    工具 <code>{step.toolName}</code>
                                  </span>
                                )}
                                {step.actionType && (
                                  <span className="activity-step-badge is-technical">
                                    动作 <code>{step.actionType}</code>
                                  </span>
                                )}
                              </div>
                            )}
                            {step.detail && (
                              <p className="activity-step-detail-text">{step.detail}</p>
                            )}
                            {step.trace && (
                              <div
                                className="activity-step-trace"
                                data-kind={step.trace.kind}
                              >
                                <strong>判断：{step.trace.summary}</strong>
                                {step.trace.basis && <span>依据：{step.trace.basis}</span>}
                                {step.trace.changedFrom && (
                                  <span>纠偏前：{step.trace.changedFrom}</span>
                                )}
                              </div>
                            )}
                          </div>
                        </details>
                      )}
                    </div>
                  </li>
                );
              })}
            </ol>
            {!anyStepOwnsPython && pythonCode && (
              <PythonCodeBlock
                artifact={pythonCode}
                taskId={log.operationId ?? null}
                limits={inlinePeekLimits}
              />
            )}
            {unmatchedTraces.length > 0 && (
              <div className="activity-traces persisted">
                <strong>判断依据与纠偏记录</strong>
                <ul>
                  {unmatchedTraces.map((trace) => (
                    <li key={trace.id} data-kind={trace.kind}>
                      <strong>{trace.summary}</strong>
                      {trace.basis && <span>依据：{trace.basis}</span>}
                      {trace.changedFrom && <span>纠偏前：{trace.changedFrom}</span>}
                    </li>
                  ))}
                </ul>
              </div>
            )}
          </div>

          {/* Antigravity 底部 `✦` 流光实时焦点栏 + 右侧同行暂停/取消控制 */}
          {live && focusText && (
            <div className="task-progress-live-focus" role="status">
              <div className="task-progress-live-focus-main">
                <span className="task-progress-focus-spark" aria-hidden="true">
                  ✦
                </span>
                <span className="agy-live-shimmer">{focusText}</span>
              </div>
              {controlsInFocusBar && (
                <div className="task-progress-focus-controls">
                  {onStop && (
                    <button
                      type="button"
                      className="activity-stop-button"
                      onClick={onStop}
                    >
                      暂停
                    </button>
                  )}
                  {onCancel && (
                    <button
                      type="button"
                      className="activity-cancel-button"
                      onClick={onCancel}
                    >
                      取消
                    </button>
                  )}
                </div>
              )}
            </div>
          )}

          {hasLongContent && (
            <div className="task-progress-bottom-actions">
              <button
                type="button"
                className="task-progress-toggle task-progress-bottom-toggle"
                aria-expanded="true"
                aria-controls={contentId}
                onClick={collapseFromBottom}
              >
                ↑ 收起执行过程
              </button>
            </div>
          )}
        </div>
      )}
    </section>
  );
}

export default TaskProgressTimeline;
