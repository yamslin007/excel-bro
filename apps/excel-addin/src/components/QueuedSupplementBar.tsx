import type { QueuedSupplement } from "@excel-bro/core";

/**
 * 输入框顶部的「补充（Queued Supplement）」微状态条（Excel / WPS 共用）：
 * - 已入列态：展示 `⏳ 待补充：<内容>` + 安全挂起说明（若有）+ `[编辑]` / `[撤回]`；
 * - 运行中正在输入态：展示 `↳ 当前任务不中断，跑完后自动补充执行`，消除误打断顾虑。
 */
export function QueuedSupplementBar({
  queued,
  holdHint,
  typingWhileRunning = false,
  onEdit,
  onWithdraw
}: {
  queued: QueuedSupplement | null;
  holdHint?: string | null;
  typingWhileRunning?: boolean;
  onEdit: () => void;
  onWithdraw: () => void;
}) {
  if (queued) {
    return (
      <div
        className="queued-supplement-bar"
        data-state={holdHint ? "held" : "queued"}
        role="status"
      >
        <div className="queued-supplement-main">
          <span className="queued-supplement-badge">待补充</span>
          <strong className="queued-supplement-text" title={queued.text}>
            {queued.text}
          </strong>
          {holdHint && (
            <span className="queued-supplement-hint">{holdHint}</span>
          )}
        </div>
        <div className="queued-supplement-actions">
          <button
            type="button"
            className="queued-supplement-action"
            onClick={onEdit}
          >
            编辑
          </button>
          <button
            type="button"
            className="queued-supplement-action is-muted"
            onClick={onWithdraw}
          >
            撤回
          </button>
        </div>
      </div>
    );
  }

  if (typingWhileRunning) {
    return (
      <div className="queued-supplement-bar is-typing-guide" role="status">
        <span className="queued-supplement-guide">
          ↳ 当前任务不中断，跑完后自动补充执行
        </span>
      </div>
    );
  }

  return null;
}

export default QueuedSupplementBar;
