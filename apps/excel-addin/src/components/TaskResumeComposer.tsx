import { useRef, useState } from "react";
import { taskResumeDecision, TASK_BLOCKER_LABEL, TASK_WRITE_STATE_LABEL, type TaskResumeRecord } from "@excel-bro/core/taskResume";
import "./recoveryComposer.css";
import "./taskResumeComposer.css";

/** Presentation only: the existing host callback retains consent, identity and task ownership. */
export function TaskResumeComposer({ record, scopeLabel, reason, originalScope, missingSheets = [],
  onPickScope, busy, resuming, canPickScope, localAnswerPending = false, onResume, onCancel
}: {
  record: TaskResumeRecord; scopeLabel: string; reason: string; originalScope: string;
  missingSheets?: string[]; onPickScope?: () => void; busy: boolean; resuming: boolean;
  canPickScope: boolean; localAnswerPending?: boolean;
  onResume: () => void | Promise<void>; onCancel: () => void;
}) {
  const decision = taskResumeDecision(record);
  const [acting, setActing] = useState(false);
  const lock = useRef(false);
  const resume = async () => {
    if (lock.current || busy || resuming) return;
    lock.current = true; setActing(true);
    try { await onResume(); } finally { lock.current = false; setActing(false); }
  };
  // This is presentation-only abbreviation, never a blocker/action classifier.
  const firstSentence = reason.trim().split(/[。！？\n]/u).find(Boolean) ?? TASK_BLOCKER_LABEL[record.blocker];
  const reasonSummary = Array.from(firstSentence).length > 100
    ? `${Array.from(firstSentence).slice(0, 100).join("")}…` : firstSentence;
  const disabled = busy || resuming || acting;
  return <section className="recovery-composer task-resume-composer" aria-label="原任务恢复" data-task-id={record.taskId}>
    <header className="recovery-composer-heading">
      <span className="recovery-composer-mode">恢复待办</span>
      <p className="recovery-composer-headline">继续处理原任务</p>
    </header>
    <div className="recovery-composer-scroll task-resume-scroll">
      <p className="recovery-composer-line" role="status">{reasonSummary}</p>
      <p className="recovery-composer-line" data-task-write-state={record.writeState}>{TASK_WRITE_STATE_LABEL[record.writeState]}</p>
      {missingSheets.length > 0 && <p className="recovery-composer-line" role="alert">当前缺少授权工作表：{missingSheets.join("、")}</p>}
      {!canPickScope && <p className="recovery-composer-line" role="alert">请先选择原任务需要的工作表。</p>}
      <details className="task-resume-details">
        <summary>查看详情</summary>
        <div className="recovery-composer-details">
          <p className="recovery-composer-detail">{reason}</p>
          <dl className="clarification-recovery-facts">
            <div><dt>中断原因</dt><dd>{TASK_BLOCKER_LABEL[record.blocker]}</dd></div>
            <div><dt>已保留的信息</dt><dd>原需求已保留{record.confirmations.length ? `，以及已提交的 ${record.confirmations.length} 项回答` : "（尚未提交补充回答）"}{localAnswerPending ? "；本地补充规则已提交（仅当前窗格内保存）" : ""}</dd></div>
            <div><dt>原表写入状态</dt><dd>{TASK_WRITE_STATE_LABEL[record.writeState]}</dd></div>
          </dl>
          <p className="recovery-composer-detail">{record.phase === "awaiting_clarification" && record.writeState === "not_written"
            ? "先核实当前授权和现场，再回到原问题作答；不会自动提交回答或写入。" : decision.detail}</p>
          <p className="recovery-composer-detail">原任务范围：{originalScope}；当前范围：{scopeLabel}</p>
        </div>
      </details>
    </div>
    <div className="recovery-composer-actions">
      <button type="button" className="recovery-composer-ghost" disabled={disabled}
        onClick={() => { if (!lock.current && !busy && !resuming) onCancel(); }}>取消任务</button>
      {onPickScope && <button type="button" className="recovery-composer-ghost" disabled={disabled}
        onClick={() => { if (!lock.current && !busy && !resuming) onPickScope(); }}>选择工作表</button>}
      <button type="button" className="recovery-composer-primary" key={decision.action}
        disabled={disabled || !canPickScope || missingSheets.length > 0}
        onClick={event => { if (event.detail <= 1) void resume(); }}>
        {record.blocker === "authorization" ? decision.actionLabel : decision.action === "reauthorize" ? "核实范围并继续原任务" : decision.actionLabel}
      </button>
    </div>
  </section>;
}
